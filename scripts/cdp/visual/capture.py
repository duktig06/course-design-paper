"""Zero-dependency pure-Python Chrome/Edge DevTools Protocol (CDP) screenshot & HTML/SVG rasterizer.

Implements a lightweight RFC 6455 WebSocket client using only Python stdlib
(``socket``, ``struct``, ``hashlib``, ``base64``, ``json``, ``subprocess``, ``urllib``).
Supports:
- Cross-platform auto-discovery of Chrome, Edge, and Chromium (no Node.js / Playwright required).
- Full ``plan.json`` protocol compatibility (loopback-only URLs, ``goto``/``click``/``fill``/
  ``select``/``wait``/``expect``/``shot``, Retina ``deviceScaleFactor=2.0``, ``clipSelector``,
  ``fullPage``, sensitive text & selector DOM masking, and ``figures.json`` output).
- Optional ``--serve-cmd`` + ``--cwd`` + ``--copy-work`` isolated project launch and guaranteed cleanup.
- Offline HTML/SVG 300 DPI rasterization helper for ``cdp.visual.diagram``.
"""
from __future__ import annotations

import base64
import hashlib
import json
import os
import re
import shlex
import shutil
import signal
import socket
import struct
import subprocess
import sys
import tempfile
import time
import urllib.error
import urllib.parse
import urllib.request
from pathlib import Path
from typing import Any

ALLOWED_ACTIONS = frozenset({'goto', 'click', 'fill', 'select', 'wait', 'expect', 'shot'})
LOCAL_HOSTS = frozenset({'127.0.0.1', 'localhost', '::1', '[::1]'})
_WS_GUID = '258EAFA5-E914-47DA-95CA-C5AB0DC85B11'

DEFAULT_REDACT_PATTERNS = [
    r'[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}',
    r'(?:sk-|ghp_|gho_|glpat-)[A-Za-z0-9_-]{12,}',
    r'/Users/[A-Za-z0-9._-]+',
    r'[A-Za-z]:\\Users\\[A-Za-z0-9._-]+',
    r'(?<!\d)1[3-9]\d{9}(?!\d)',
]


def _find_windows_browser() -> str | None:
    if os.name == 'nt':
        try:
            import winreg
            for hive in (winreg.HKEY_LOCAL_MACHINE, winreg.HKEY_CURRENT_USER):
                for sub in (
                    r'SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\chrome.exe',
                    r'SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\msedge.exe',
                ):
                    try:
                        with winreg.OpenKey(hive, sub) as key:
                            val, _ = winreg.QueryValueEx(key, '')
                            if val and Path(val).is_file():
                                return str(val)
                    except OSError:
                        continue
        except Exception:
            pass
    local_app = os.environ.get('LOCALAPPDATA', '')
    for cand in (
        r'C:\Program Files\Google\Chrome\Application\chrome.exe',
        r'C:\Program Files (x86)\Google\Chrome\Application\chrome.exe',
        os.path.join(local_app, r'Google\Chrome\Application\chrome.exe') if local_app else '',
        r'C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe',
        r'C:\Program Files\Microsoft\Edge\Application\msedge.exe',
        os.path.join(local_app, r'Microsoft\Edge\Application\msedge.exe') if local_app else '',
    ):
        if cand and Path(cand).is_file():
            return cand
    return None


def find_browser() -> str | None:
    """Auto-discover a local Chromium-based browser (Chrome, Edge, Chromium) across OSes."""
    override = os.environ.get('CDP_BROWSER', '').strip()
    if override:
        if override.lower() in ('none', 'off', '0', 'false'):
            return None
        hit = shutil.which(override) or (override if Path(override).is_file() else None)
        return hit

    if sys.platform == 'darwin':
        for cand in (
            '/Applications/Google Chrome.app/Contents/MacOS/Google Chrome',
            '/Applications/Microsoft Edge.app/Contents/MacOS/Microsoft Edge',
            '/Applications/Chromium.app/Contents/MacOS/Chromium',
            '/Applications/Brave Browser.app/Contents/MacOS/Brave Browser',
        ):
            if Path(cand).is_file():
                return cand
    elif os.name == 'nt':
        win = _find_windows_browser()
        if win:
            return win

    for name in (
        'google-chrome',
        'google-chrome-stable',
        'chromium',
        'chromium-browser',
        'microsoft-edge',
        'microsoft-edge-stable',
    ):
        hit = shutil.which(name)
        if hit:
            return hit
    return None


def _pick_free_port() -> int:
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
        s.bind(('127.0.0.1', 0))
        return int(s.getsockname()[1])


def _validate_loopback_url(raw_url: str) -> urllib.parse.ParseResult:
    if not isinstance(raw_url, str) or not raw_url.strip():
        raise ValueError('URL 不能为空')
    u = urllib.parse.urlparse(raw_url.strip())
    host = (u.hostname or '').lower()
    if u.scheme not in ('http', 'https') or host not in LOCAL_HOSTS or u.username or u.password:
        raise ValueError('仅允许抓取本机回环地址 (127.0.0.1 / localhost / [::1])，禁止访问外部站点')
    return u


def validate_plan(plan: dict[str, Any]) -> urllib.parse.ParseResult:
    """Validate ``plan.json`` schema and loopback-only URL constraints."""
    if not isinstance(plan, dict):
        raise ValueError('plan.json 须为 JSON 对象')
    url = _validate_loopback_url(str(plan.get('url', '')))
    steps = plan.get('steps')
    if not isinstance(steps, list) or not steps:
        raise ValueError('plan.json 须包含非空 steps 数组')
    for idx, step in enumerate(steps):
        if not isinstance(step, dict) or step.get('action') not in ALLOWED_ACTIONS:
            raise ValueError(f'steps[{idx}] 缺少合法 action（允许: {", ".join(sorted(ALLOWED_ACTIONS))}）')
        act = step['action']
        if act == 'goto':
            _validate_loopback_url(str(step.get('url', '')))
        elif act in ('click', 'fill', 'select', 'wait', 'expect') and not step.get('selector'):
            raise ValueError(f'steps[{idx}] ({act}) 缺少 selector')
        elif act == 'shot':
            name = str(step.get('name', ''))
            if not name or not re.fullmatch(r'[A-Za-z0-9_-]+\.png', name):
                raise ValueError(f'steps[{idx}] (shot) 的 name 须为简单 PNG 文件名 (如 result.png)')
    return url


def probe_url(raw_url: str, timeout: float = 2.0) -> bool:
    try:
        req = urllib.request.Request(raw_url, method='GET')
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            return 200 <= resp.status < 500
    except urllib.error.HTTPError as exc:
        return 200 <= exc.code < 500
    except Exception:
        return False


def wait_for_url(raw_url: str, max_wait_ms: int = 15000, interval_ms: int = 250) -> bool:
    deadline = time.monotonic() + max_wait_ms / 1000.0
    while time.monotonic() < deadline:
        if probe_url(raw_url):
            return True
        time.sleep(interval_ms / 1000.0)
    return False


class _MinimalWebSocket:
    """RFC 6455 client WebSocket over raw stdlib TCP socket (loopback CDP only)."""

    def __init__(self, ws_url: str, timeout: float = 30.0) -> None:
        parsed = urllib.parse.urlparse(ws_url)
        host = parsed.hostname or '127.0.0.1'
        port = parsed.port or 80
        path = parsed.path or '/'
        if parsed.query:
            path += '?' + parsed.query

        self._sock = socket.create_connection((host, port), timeout=timeout)
        self._sock.settimeout(timeout)
        self._buf = bytearray()

        key = base64.b64encode(os.urandom(16)).decode('ascii')
        handshake = (
            f'GET {path} HTTP/1.1\r\n'
            f'Host: {host}:{port}\r\n'
            'Upgrade: websocket\r\n'
            'Connection: Upgrade\r\n'
            f'Sec-WebSocket-Key: {key}\r\n'
            'Sec-WebSocket-Version: 13\r\n\r\n'
        ).encode('ascii')
        self._sock.sendall(handshake)

        header_bytes = self._read_until(b'\r\n\r\n')
        header_text = header_bytes.decode('latin-1', errors='replace')
        if ' 101 ' not in header_text.splitlines()[0]:
            self.close()
            raise RuntimeError(f'CDP WebSocket 握手失败: {header_text.splitlines()[0]}')
        expected_accept = base64.b64encode(hashlib.sha1((key + _WS_GUID).encode('ascii')).digest()).decode('ascii')
        if expected_accept not in header_text:
            self.close()
            raise RuntimeError('CDP WebSocket Sec-WebSocket-Accept 校验失败')

    def _read_exact(self, n: int) -> bytes:
        while len(self._buf) < n:
            chunk = self._sock.recv(max(4096, n - len(self._buf)))
            if not chunk:
                raise ConnectionError('CDP WebSocket 连接已关闭')
            self._buf.extend(chunk)
        out = bytes(self._buf[:n])
        del self._buf[:n]
        return out

    def _read_until(self, marker: bytes) -> bytes:
        while True:
            idx = self._buf.find(marker)
            if idx != -1:
                end = idx + len(marker)
                out = bytes(self._buf[:end])
                del self._buf[:end]
                return out
            chunk = self._sock.recv(4096)
            if not chunk:
                raise ConnectionError('CDP WebSocket 握手中断')
            self._buf.extend(chunk)

    def _send_frame(self, opcode: int, payload: bytes) -> None:
        fin_op = 0x80 | (opcode & 0x0F)
        length = len(payload)
        mask_key = os.urandom(4)
        header = bytearray([fin_op])
        if length < 126:
            header.append(0x80 | length)
        elif length < 65536:
            header.append(0x80 | 126)
            header.extend(struct.pack('!H', length))
        else:
            header.append(0x80 | 127)
            header.extend(struct.pack('!Q', length))
        header.extend(mask_key)
        masked = bytes(b ^ mask_key[i & 3] for i, b in enumerate(payload))
        self._sock.sendall(bytes(header) + masked)

    def send_text(self, text: str) -> None:
        self._send_frame(0x1, text.encode('utf-8'))

    def recv_text(self, timeout: float = 30.0) -> str:
        self._sock.settimeout(timeout)
        fragments: list[bytes] = []
        while True:
            b1, b2 = self._read_exact(2)
            fin = bool(b1 & 0x80)
            opcode = b1 & 0x0F
            masked = bool(b2 & 0x80)
            length = b2 & 0x7F
            if length == 126:
                length = struct.unpack('!H', self._read_exact(2))[0]
            elif length == 127:
                length = struct.unpack('!Q', self._read_exact(8))[0]
            mask_key = self._read_exact(4) if masked else None
            payload = self._read_exact(length) if length else b''
            if mask_key is not None:
                payload = bytes(b ^ mask_key[i & 3] for i, b in enumerate(payload))

            if opcode == 0x8:  # close
                raise ConnectionError('CDP WebSocket 收到关闭帧')
            if opcode == 0x9:  # ping -> pong
                self._send_frame(0xA, payload)
                continue
            if opcode == 0xA:  # pong
                continue
            if opcode in (0x0, 0x1, 0x2):
                fragments.append(payload)
                if fin:
                    return b''.join(fragments).decode('utf-8', errors='replace')

    def close(self) -> None:
        try:
            self._send_frame(0x8, b'')
        except Exception:
            pass
        try:
            self._sock.close()
        except Exception:
            pass


class CDPClient:
    """Headless Chrome/Edge DevTools Protocol session with guaranteed subprocess cleanup."""

    def __init__(self, browser_exe: str | None = None, *, width: int = 1280, height: int = 800, scale: float = 2.0) -> None:
        self.browser_exe = browser_exe or find_browser()
        if not self.browser_exe:
            raise RuntimeError(
                '未探测到本机 Chrome / Edge / Chromium 浏览器。请安装 Chrome/Edge 或设置 CDP_BROWSER 环境变量'
            )
        self.width = int(width)
        self.height = int(height)
        self.scale = float(scale)
        self._tmp_dir: tempfile.TemporaryDirectory | None = None
        self._proc: subprocess.Popen | None = None
        self._ws: _MinimalWebSocket | None = None
        self._msg_id = 0

    def __enter__(self) -> 'CDPClient':
        self.start()
        return self

    def __exit__(self, exc_type, exc, tb) -> None:
        self.close()

    def start(self) -> None:
        try:
            self._start_inner()
        except Exception:
            self.close()
            raise

    def _start_inner(self) -> None:
        port = _pick_free_port()
        self._tmp_dir = tempfile.TemporaryDirectory(prefix='cdp_browser_')
        profile_dir = Path(self._tmp_dir.name) / 'profile'
        profile_dir.mkdir(parents=True, exist_ok=True)
        cmd = [
            self.browser_exe,
            '--headless=new',
            f'--remote-debugging-port={port}',
            '--remote-debugging-address=127.0.0.1',
            f'--user-data-dir={profile_dir}',
            '--no-first-run',
            '--no-default-browser-check',
            '--disable-gpu',
            '--disable-extensions',
            '--disable-background-networking',
            '--disable-sync',
            '--disable-translate',
            '--metrics-recording-only',
            '--mute-audio',
            '--hide-scrollbars',
            f'--window-size={self.width},{self.height}',
            f'--force-device-scale-factor={self.scale}',
            'about:blank',
        ]
        if sys.platform.startswith('linux') and hasattr(os, 'geteuid') and os.geteuid() == 0:
            cmd.insert(2, '--no-sandbox')

        self._proc = subprocess.Popen(
            cmd,
            stdout=subprocess.DEVNULL,
            stderr=subprocess.PIPE,
        )

        # Wait for DevTools HTTP endpoint to expose a page target
        ws_url = None
        deadline = time.monotonic() + 20.0
        list_url = f'http://127.0.0.1:{port}/json/list'
        while time.monotonic() < deadline:
            if self._proc.poll() is not None:
                stderr_txt = ''
                try:
                    stderr_txt = (self._proc.stderr.read() or b'').decode('utf-8', 'replace')[:400]
                except Exception:
                    pass
                raise RuntimeError(f'无头浏览器提前退出 (code={self._proc.returncode}): {stderr_txt}')
            try:
                with urllib.request.urlopen(list_url, timeout=1.5) as resp:
                    targets = json.loads(resp.read().decode('utf-8'))
                page_target = next((t for t in targets if t.get('type') == 'page' and t.get('webSocketDebuggerUrl')), None)
                if page_target:
                    ws_url = page_target['webSocketDebuggerUrl']
                    break
            except Exception:
                time.sleep(0.15)
        if not ws_url:
            self.close()
            raise RuntimeError('无头浏览器 DevTools 端口未在 20 秒内就绪')

        self._ws = _MinimalWebSocket(ws_url, timeout=30.0)
        self.call('Page.enable')
        self.call('Runtime.enable')
        self.set_viewport(self.width, self.height, self.scale)

    def call(self, method: str, params: dict[str, Any] | None = None, timeout: float = 30.0) -> dict[str, Any]:
        assert self._ws is not None
        self._msg_id += 1
        req_id = self._msg_id
        payload = {'id': req_id, 'method': method}
        if params:
            payload['params'] = params
        self._ws.send_text(json.dumps(payload, ensure_ascii=False))
        deadline = time.monotonic() + timeout
        while time.monotonic() < deadline:
            remaining = max(0.5, deadline - time.monotonic())
            raw = self._ws.recv_text(timeout=remaining)
            msg = json.loads(raw)
            if msg.get('id') == req_id:
                if 'error' in msg:
                    raise RuntimeError(f'CDP {method} 失败: {msg["error"]}')
                return msg.get('result', {})
        raise TimeoutError(f'CDP {method} 超时 ({timeout}s)')

    def set_viewport(self, width: int, height: int, scale: float = 2.0) -> None:
        self.width = int(width)
        self.height = int(height)
        self.scale = float(scale)
        self.call('Emulation.setDeviceMetricsOverride', {
            'width': self.width,
            'height': self.height,
            'deviceScaleFactor': self.scale,
            'mobile': False,
        })

    def eval_js(self, expr: str, *, await_promise: bool = True, timeout: float = 20.0) -> Any:
        res = self.call('Runtime.evaluate', {
            'expression': expr,
            'awaitPromise': await_promise,
            'returnByValue': True,
        }, timeout=timeout)
        if 'exceptionDetails' in res:
            desc = res['exceptionDetails'].get('exception', {}).get('description') or res['exceptionDetails'].get('text', '')
            raise RuntimeError(f'页面脚本执行错误: {desc}')
        return res.get('result', {}).get('value')

    def navigate(self, url: str, timeout: float = 20.0) -> None:
        self.call('Page.navigate', {'url': url}, timeout=timeout)
        deadline = time.monotonic() + timeout
        while time.monotonic() < deadline:
            ready = self.eval_js('document.readyState', await_promise=False)
            if ready in ('interactive', 'complete'):
                break
            time.sleep(0.1)
        try:
            self.eval_js('document.fonts && document.fonts.ready ? document.fonts.ready.then(() => true) : true', timeout=5.0)
        except Exception:
            pass
        time.sleep(0.15)

    def set_content(self, html: str, timeout: float = 15.0) -> None:
        tree = self.call('Page.getFrameTree', timeout=timeout)
        frame_id = tree['frameTree']['frame']['id']
        self.call('Page.setDocumentContent', {'frameId': frame_id, 'html': html}, timeout=timeout)
        try:
            self.eval_js('document.fonts && document.fonts.ready ? document.fonts.ready.then(() => true) : true', timeout=5.0)
        except Exception:
            pass
        time.sleep(0.08)

    def wait_selector(self, selector: str, timeout: float = 12.0) -> None:
        sel_js = json.dumps(selector)
        deadline = time.monotonic() + timeout
        while time.monotonic() < deadline:
            ok = self.eval_js(
                f'(() => {{ const el = document.querySelector({sel_js}); '
                'if (!el) return false; const r = el.getBoundingClientRect(); '
                'return r.width > 0 && r.height > 0; })()',
                await_promise=False,
            )
            if ok:
                return
            time.sleep(0.12)
        raise TimeoutError(f'等待元素可见超时: {selector}')

    def click(self, selector: str, timeout: float = 12.0) -> None:
        self.wait_selector(selector, timeout=timeout)
        sel_js = json.dumps(selector)
        self.eval_js(
            f'(() => {{ const el = document.querySelector({sel_js}); el.scrollIntoView({{block:"center"}}); el.click(); return true; }})()',
            await_promise=False,
        )
        time.sleep(0.15)

    def fill(self, selector: str, value: str, timeout: float = 12.0) -> None:
        self.wait_selector(selector, timeout=timeout)
        sel_js = json.dumps(selector)
        val_js = json.dumps(str(value))
        self.eval_js(
            f'(() => {{ const el = document.querySelector({sel_js}); el.focus(); '
            f'const setter = Object.getOwnPropertyDescriptor(Object.getPrototypeOf(el), "value")?.set; '
            f'if (setter) setter.call(el, {val_js}); else el.value = {val_js}; '
            'el.dispatchEvent(new Event("input", {bubbles:true})); '
            'el.dispatchEvent(new Event("change", {bubbles:true})); return true; })()',
            await_promise=False,
        )

    def select(self, selector: str, value: str, timeout: float = 12.0) -> None:
        self.wait_selector(selector, timeout=timeout)
        sel_js = json.dumps(selector)
        val_js = json.dumps(str(value))
        self.eval_js(
            f'(() => {{ const el = document.querySelector({sel_js}); el.value = {val_js}; '
            'el.dispatchEvent(new Event("change", {bubbles:true})); return true; })()',
            await_promise=False,
        )

    def expect_text(self, selector: str, expected: str, timeout: float = 12.0) -> None:
        self.wait_selector(selector, timeout=timeout)
        sel_js = json.dumps(selector)
        deadline = time.monotonic() + timeout
        last_txt = ''
        while time.monotonic() < deadline:
            last_txt = str(self.eval_js(f'document.querySelector({sel_js})?.innerText || ""', await_promise=False) or '')
            if expected in last_txt:
                return
            time.sleep(0.15)
        raise AssertionError(f'断言失败: {selector} 未包含预期文本 {expected!r}（实际: {last_txt[:80]!r}）')

    def redact_dom(self, extra_patterns: list[str] | None = None, mask_selectors: list[str] | None = None) -> None:
        patterns = list(DEFAULT_REDACT_PATTERNS) + list(extra_patterns or [])
        sels = list(mask_selectors or [])
        self.eval_js(
            f'(() => {{'
            f'const pats = {json.dumps(patterns)}.map(p => new RegExp(p, "g"));'
            'const w = document.createTreeWalker(document.body, NodeFilter.SHOW_TEXT);'
            'const nodes = []; while (w.nextNode()) nodes.push(w.currentNode);'
            'for (const n of nodes) {'
            '  let t = n.nodeValue || ""; let ch = false;'
            '  for (const re of pats) { if (re.test(t)) { t = t.replace(re, "[REDACTED]"); ch = true; } }'
            '  if (ch) n.nodeValue = t;'
            '}'
            f'for (const sel of {json.dumps(sels)}) {{'
            '  document.querySelectorAll(sel).forEach(el => {'
            '    el.style.backgroundColor = "#374151"; el.style.color = "#374151";'
            '    el.style.borderRadius = "3px"; el.style.userSelect = "none";'
            '  });'
            '}'
            'return true; })()',
            await_promise=False,
        )

    def screenshot(self, dest: Path, *, clip_selector: str | None = None, full_page: bool = False) -> bytes:
        params: dict[str, Any] = {'format': 'png'}
        if clip_selector:
            sel_js = json.dumps(clip_selector)
            rect = self.eval_js(
                f'(() => {{ const el = document.querySelector({sel_js}); '
                'if (!el) return null; const r = el.getBoundingClientRect(); '
                'return {x: r.left + window.scrollX, y: r.top + window.scrollY, width: r.width, height: r.height}; })()',
                await_promise=False,
            )
            if not rect or rect['width'] <= 0 or rect['height'] <= 0:
                raise RuntimeError(f'无法定位裁剪元素或尺寸为 0: {clip_selector}')
            params['clip'] = {
                'x': max(0.0, float(rect['x'])),
                'y': max(0.0, float(rect['y'])),
                'width': float(rect['width']),
                'height': float(rect['height']),
                'scale': self.scale,
            }
            params['captureBeyondViewport'] = True
        elif full_page:
            metrics = self.eval_js(
                '({width: Math.max(document.documentElement.scrollWidth, window.innerWidth), '
                'height: Math.max(document.documentElement.scrollHeight, window.innerHeight)})',
                await_promise=False,
            )
            params['clip'] = {
                'x': 0,
                'y': 0,
                'width': float(metrics['width']),
                'height': float(metrics['height']),
                'scale': self.scale,
            }
            params['captureBeyondViewport'] = True
        res = self.call('Page.captureScreenshot', params, timeout=30.0)
        png_bytes = base64.b64decode(res['data'])
        dest.parent.mkdir(parents=True, exist_ok=True)
        dest.write_bytes(png_bytes)
        return png_bytes

    def close(self) -> None:
        if self._ws is not None:
            self._ws.close()
            self._ws = None
        if self._proc is not None:
            try:
                self._proc.terminate()
                self._proc.wait(timeout=4)
            except Exception:
                try:
                    self._proc.kill()
                    self._proc.wait(timeout=2)
                except Exception:
                    pass
            try:
                if self._proc.stderr:
                    self._proc.stderr.close()
            except Exception:
                pass
            self._proc = None
        if self._tmp_dir is not None:
            try:
                self._tmp_dir.cleanup()
            except Exception:
                pass
            self._tmp_dir = None


def render_html_to_png(
    html: str,
    dest: Path,
    *,
    width: int = 1200,
    height: int = 800,
    scale: float = 2.0,
    clip_selector: str | None = '#diagram-root',
    browser_exe: str | None = None,
) -> Path:
    """Render an offline HTML/SVG snippet to a crisp 300 DPI PNG via headless Chrome/Edge CDP."""
    with CDPClient(browser_exe=browser_exe, width=width, height=height, scale=scale) as client:
        client.set_content(html)
        raw = client.screenshot(dest, clip_selector=clip_selector)
    # Tag PNG with 300 DPI metadata so Word embeds at crisp print dimensions
    try:
        from io import BytesIO
        from PIL import Image
        with Image.open(BytesIO(raw)) as im:
            im.save(dest, 'PNG', dpi=(300, 300))
    except Exception:
        pass
    return dest


def _terminate_process_tree(proc: subprocess.Popen) -> None:
    if proc.poll() is not None:
        return
    try:
        if os.name != 'nt':
            os.killpg(os.getpgid(proc.pid), signal.SIGTERM)
        else:
            proc.terminate()
        proc.wait(timeout=4)
    except Exception:
        try:
            if os.name != 'nt':
                os.killpg(os.getpgid(proc.pid), signal.SIGKILL)
            else:
                proc.kill()
            proc.wait(timeout=2)
        except Exception:
            pass


def run_capture_plan(
    plan: dict[str, Any],
    out_dir: Path,
    *,
    serve_cmd: str | None = None,
    cwd: Path | None = None,
    copy_work: bool = False,
    serve_timeout_ms: int = 15000,
    browser_exe: str | None = None,
) -> dict[str, Any]:
    """Execute a loopback capture plan via zero-dependency Chrome/Edge CDP and emit ``figures.json``."""
    url = validate_plan(plan)
    out_dir = Path(out_dir).resolve()
    out_dir.mkdir(parents=True, exist_ok=True)

    work_tmp: tempfile.TemporaryDirectory | None = None
    serve_proc: subprocess.Popen | None = None
    try:
        run_cwd = Path(cwd).resolve() if cwd else Path.cwd()
        if copy_work and serve_cmd:
            work_tmp = tempfile.TemporaryDirectory(prefix='cdp_workcopy_')
            copied = Path(work_tmp.name) / run_cwd.name
            shutil.copytree(
                run_cwd,
                copied,
                ignore=shutil.ignore_patterns('.git', 'node_modules', '.venv', '__pycache__', 'dist', 'build'),
            )
            run_cwd = copied

        if serve_cmd:
            argv = shlex.split(serve_cmd) if isinstance(serve_cmd, str) else list(serve_cmd)
            popen_kwargs: dict[str, Any] = {
                'cwd': str(run_cwd),
                'stdout': subprocess.DEVNULL,
                'stderr': subprocess.DEVNULL,
            }
            if os.name != 'nt':
                popen_kwargs['start_new_session'] = True
            serve_proc = subprocess.Popen(argv, **popen_kwargs)

        if plan.get('waitForUrl', True) is not False:
            wait_ms = int(plan.get('waitForUrlMs') or serve_timeout_ms)
            if not wait_for_url(plan['url'], max_wait_ms=wait_ms):
                raise RuntimeError(f'本机服务在 {wait_ms}ms 内未就绪: {plan["url"]}')

        vp = plan.get('viewport') or {'width': 1280, 'height': 800}
        scale = float(plan.get('deviceScaleFactor', 2.0))
        timeout_s = float(plan.get('timeoutMs', 12000)) / 1000.0
        extra_redact = list(plan.get('redactPatterns') or [])
        global_masks = list(plan.get('redactSelectors') or [])
        figures: list[dict[str, Any]] = []
        shots: list[str] = []

        with CDPClient(browser_exe=browser_exe, width=int(vp.get('width', 1280)), height=int(vp.get('height', 800)), scale=scale) as client:
            client.navigate(plan['url'], timeout=timeout_s)
            for step in plan['steps']:
                act = step['action']
                if act == 'goto':
                    _validate_loopback_url(step['url'])
                    client.navigate(step['url'], timeout=timeout_s)
                elif act == 'click':
                    client.click(step['selector'], timeout=timeout_s)
                elif act == 'fill':
                    client.fill(step['selector'], str(step.get('value', '')), timeout=timeout_s)
                elif act == 'select':
                    client.select(step['selector'], str(step.get('value', '')), timeout=timeout_s)
                elif act == 'wait':
                    client.wait_selector(step['selector'], timeout=timeout_s)
                elif act == 'expect':
                    client.expect_text(step['selector'], str(step.get('text', '')), timeout=timeout_s)
                elif act == 'shot':
                    dest = out_dir / step['name']
                    if dest.exists():
                        raise FileExistsError(f'拒绝覆盖已有截图: {dest}')
                    if plan.get('redactSensitiveText', True) is not False or step.get('mask') or global_masks:
                        masks = list(global_masks) + list(step.get('mask') or [])
                        client.redact_dom(extra_patterns=extra_redact, mask_selectors=masks)
                    clip_sel = step.get('clipSelector') or step.get('selector')
                    full_page = bool(step.get('fullPage', False))
                    client.screenshot(dest, clip_selector=clip_sel, full_page=full_page)
                    shots.append(step['name'])
                    caption = step.get('caption') or f'界面实测截图（{Path(step["name"]).stem}）'
                    figures.append({
                        'figure': caption,
                        'file': f'{out_dir.name}/{step["name"]}',
                        'width': float(step.get('width', 13.0)),
                        'lead': step.get('lead', '系统运行结果如{ref}所示。'),
                        'note': step.get('note', f'本机回环测试环境（{url.netloc}）自动采集并脱敏。'),
                        'analysis': step.get('analysis', '由{ref}可见目标界面按预期呈现，关键输出与测试用例一致。'),
                    })

        if figures:
            (out_dir / 'figures.json').write_text(json.dumps(figures, ensure_ascii=False, indent=2) + '\n', encoding='utf-8')
        return {
            'ok': True,
            'backend': 'python-cdp',
            'browser': browser_exe or find_browser(),
            'output_dir': str(out_dir),
            'shots': shots,
            'figures_json': str(out_dir / 'figures.json') if figures else None,
        }
    finally:
        if serve_proc is not None:
            _terminate_process_tree(serve_proc)
        if work_tmp is not None:
            try:
                work_tmp.cleanup()
            except Exception:
                pass


__all__ = [
    'CDPClient',
    'find_browser',
    'probe_url',
    'render_html_to_png',
    'run_capture_plan',
    'validate_plan',
    'wait_for_url',
]

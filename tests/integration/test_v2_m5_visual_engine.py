"""M5 tests: zero-dependency Python Chrome/Edge CDP capture engine and 6-type 4-tier academic diagram engine."""
from __future__ import annotations

import http.server
import json
import os
import socketserver
import sys
import tempfile
import threading
import unittest
from pathlib import Path

from PIL import Image

ROOT = Path(__file__).resolve().parents[2]
if str(ROOT / 'scripts') not in sys.path:
    sys.path.insert(0, str(ROOT / 'scripts'))


_DEMO_HTML = """<!doctype html>
<html lang="zh-CN">
<head><meta charset="utf-8"><title>课设实测演示</title>
<style>
  body { font-family: sans-serif; padding: 24px; background: #fff; color: #111; }
  #panel { border: 2px solid #1F4E79; padding: 16px; width: 420px; border-radius: 8px; }
  .secret-box { margin-top: 8px; padding: 4px 8px; background: #f3f4f6; }
</style>
</head>
<body>
  <h1>课程设计管理系统</h1>
  <div id="panel">
    <input id="user" type="text" placeholder="用户名" />
    <button id="btn-login" onclick="document.getElementById('status').innerText='登录成功：' + document.getElementById('user').value">登录</button>
    <p id="status">未登录</p>
    <p id="contact">联系邮箱：tester@university.edu.cn，手机：13800138000</p>
    <div class="secret-box">内部令牌：sk-testsecretkey12345678</div>
  </div>
</body>
</html>
"""


class _QuietHandler(http.server.BaseHTTPRequestHandler):
    def do_GET(self):
        body = _DEMO_HTML.encode('utf-8')
        self.send_response(200)
        self.send_header('Content-Type', 'text/html; charset=utf-8')
        self.send_header('Content-Length', str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def log_message(self, format, *args):
        return


def _browser_can_launch() -> bool:
    from cdp.visual.capture import CDPClient, find_browser
    if not find_browser():
        return False
    try:
        with CDPClient(width=400, height=300, scale=1.0) as client:
            client.set_content('<html><body>ok</body></html>')
        return True
    except Exception:
        return False


class M5VisualEngineTests(unittest.TestCase):
    def setUp(self):
        self._tmp = tempfile.TemporaryDirectory(prefix='cdp_m5_')
        self.root = Path(self._tmp.name)

    def tearDown(self):
        self._tmp.cleanup()

    def test_capture_plan_validation_rejects_external_urls(self):
        from cdp.visual.capture import validate_plan

        with self.assertRaises(ValueError):
            validate_plan({'url': 'https://example.com', 'steps': [{'action': 'shot', 'name': 'a.png'}]})
        with self.assertRaises(ValueError):
            validate_plan({'url': 'http://127.0.0.1:8000', 'steps': [{'action': 'goto', 'url': 'https://evil.test'}]})
        u = validate_plan({'url': 'http://127.0.0.1:8000/', 'steps': [{'action': 'shot', 'name': 'ok.png'}]})
        self.assertEqual(u.hostname, '127.0.0.1')

    def test_diagram_all_6_types_and_pillow_fallback(self):
        from cdp.visual.diagram import build, build_from_file

        # Force Pillow/SVG degradation path with CDP_BROWSER=none to guarantee offline zero-browser support
        old_env = os.environ.get('CDP_BROWSER')
        os.environ['CDP_BROWSER'] = 'none'
        try:
            # 1) Layered architecture
            out_layers = self.root / 'layers'
            res_l = build({
                'layers': [[['web', '前端界面']], [['api', '业务网关'], ['auth', '鉴权服务']], [['db', 'SQLite 存储']]],
                'edges': [['web', 'api', 'HTTP'], ['api', 'db', 'SQL'], ['web', 'db', '旁路']],
            }, out_layers)
            self.assertTrue(res_l['ok'])
            self.assertTrue((out_layers / 'diagram.png').is_file())
            self.assertTrue((out_layers / 'diagram.drawio').is_file())

            # 2) E-R diagram
            out_er = self.root / 'er'
            res_er = build({
                'type': 'er',
                'title': '核心实体关系图',
                'entities': [
                    {'id': 'user', 'name': '用户表', 'fields': [{'name': 'id', 'type': 'INT', 'pk': True}, {'name': 'name', 'type': 'VARCHAR'}]},
                    {'id': 'order', 'name': '订单表', 'fields': [{'name': 'id', 'type': 'INT', 'pk': True}, {'name': 'user_id', 'type': 'INT', 'fk': True}]},
                ],
                'relations': [{'from': 'user', 'to': 'order', 'cardinality': '1:N', 'label': '下单'}],
            }, out_er)
            self.assertTrue(res_er['ok'])
            self.assertTrue((out_er / 'diagram.svg').is_file())
            self.assertTrue((out_er / 'diagram.png').is_file())

            # 3) Flowchart / State machine with cycle back-edge & decision diamond
            out_flow = self.root / 'flow'
            res_f = build({
                'type': 'flow',
                'title': '请求重试状态机',
                'nodes': [
                    {'id': 's', 'label': '接收请求', 'shape': 'start'},
                    {'id': 'c', 'label': '校验通过?', 'shape': 'decision'},
                    {'id': 'ok', 'label': '写入存储', 'shape': 'db'},
                ],
                'edges': [['s', 'c'], ['c', 'ok', '是'], ['c', 's', '重试']],
            }, out_flow)
            self.assertTrue(res_f['ok'])
            self.assertIn('<polygon', (out_flow / 'diagram.svg').read_text('utf-8'))

            # 4) Academic charts: grouped_bar (with yerr & hatch), line, scatter, box
            for chart_kind, spec in (
                ('grouped_bar', {
                    'chart': 'grouped_bar', 'backend': 'pillow', 'title': '多方案延迟对比',
                    'categories': ['100并发', '300并发', '500并发'],
                    'ylabel': 'ms',
                    'series': [
                        {'name': '基线', 'values': [120, 210, 340], 'yerr': [8, 12, 18]},
                        {'name': '优化', 'values': [42, 68, 95], 'yerr': [3, 5, 6]},
                    ],
                }),
                ('line', {
                    'chart': 'line', 'backend': 'pillow', 'categories': ['T1', 'T2', 'T3'],
                    'series': [{'name': '吞吐', 'values': [100, 180, 240], 'yerr': [5, 8, 10]}],
                }),
                ('scatter', {
                    'chart': 'scatter', 'backend': 'pillow',
                    'series': [{'name': '样本A', 'x': [1, 2, 3, 4], 'values': [2.1, 3.8, 5.2, 7.9]}],
                }),
                ('box', {
                    'chart': 'box', 'backend': 'pillow', 'title': '延迟分布箱线图',
                    'series': [
                        {'name': '基线', 'values': [90, 110, 125, 140, 160]},
                        {'name': '优化', 'values': [30, 38, 42, 48, 55]},
                    ],
                }),
            ):
                out_c = self.root / f'chart_{chart_kind}'
                res_c = build(spec, out_c)
                self.assertTrue(res_c['ok'])
                png_p = out_c / 'chart.png'
                self.assertTrue(png_p.is_file())
                with Image.open(png_p) as im:
                    self.assertGreaterEqual(im.width, 1200)

            # 5) Declarative SVG file input
            svg_in = self.root / 'custom.svg'
            svg_in.write_text('<svg xmlns="http://www.w3.org/2000/svg" width="400" height="200"><rect width="400" height="200" fill="#fff"/></svg>', encoding='utf-8')
            out_svg = self.root / 'out_svg'
            res_svg = build_from_file(svg_in, out_svg)
            self.assertTrue(res_svg['ok'])
            self.assertTrue((out_svg / 'diagram.svg').is_file())

            # 6) Offline Mermaid (.mmd) files: flowchart, erDiagram, sequenceDiagram, stateDiagram
            for name, mmd_text in (
                ('flow', 'flowchart LR\n  A([开始]) --> B{鉴权}\n  B -->|通过| C[(数据库)]\n'),
                ('er', 'erDiagram\n  USER {\n    int id PK\n    string name\n  }\n  USER ||--o{ ORDER : places\n'),
                ('seq', 'sequenceDiagram\n  Client->>Server: POST /login\n  Server-->>Client: 200 OK\n'),
                ('state', 'stateDiagram-v2\n  [*] --> Idle\n  Idle --> Running: start\n  Running --> [*]: done\n'),
            ):
                mmd_p = self.root / f'{name}.mmd'
                mmd_p.write_text(mmd_text, encoding='utf-8')
                out_m = self.root / f'mmd_{name}'
                res_m = build_from_file(mmd_p, out_m)
                self.assertTrue(res_m['ok'], res_m)
                self.assertTrue((out_m / 'diagram.svg').is_file())
                self.assertTrue((out_m / 'diagram.png').is_file())
        finally:
            if old_env is None:
                os.environ.pop('CDP_BROWSER', None)
            else:
                os.environ['CDP_BROWSER'] = old_env

    def test_cdp_capture_end_to_end_with_local_http_server(self):
        if not _browser_can_launch():
            self.skipTest('Local Chrome/Edge headless CDP unavailable in current execution environment')

        from cdp.visual.capture import run_capture_plan

        httpd = socketserver.TCPServer(('127.0.0.1', 0), _QuietHandler)
        port = httpd.server_address[1]
        thread = threading.Thread(target=httpd.serve_forever, daemon=True)
        thread.start()
        try:
            plan = {
                'url': f'http://127.0.0.1:{port}/',
                'viewport': {'width': 1024, 'height': 720},
                'deviceScaleFactor': 2.0,
                'redactSelectors': ['.secret-box'],
                'steps': [
                    {'action': 'fill', 'selector': '#user', 'value': '张三'},
                    {'action': 'click', 'selector': '#btn-login'},
                    {'action': 'expect', 'selector': '#status', 'text': '登录成功：张三'},
                    {'action': 'shot', 'name': 'login_full.png', 'caption': '系统登录成功全页界面'},
                    {'action': 'shot', 'name': 'login_panel.png', 'clipSelector': '#panel', 'caption': '核心登录卡片局部裁剪'},
                ],
            }
            out_dir = self.root / 'shots'
            res = run_capture_plan(plan, out_dir)
            self.assertTrue(res['ok'], res)
            self.assertEqual(res['backend'], 'python-cdp')
            full_png = out_dir / 'login_full.png'
            clip_png = out_dir / 'login_panel.png'
            self.assertTrue(full_png.is_file())
            self.assertTrue(clip_png.is_file())
            with Image.open(full_png) as im_full, Image.open(clip_png) as im_clip:
                # 2x Retina full viewport screenshot
                self.assertGreaterEqual(im_full.width, 1800)
                # Clipped element screenshot is strictly smaller than full viewport
                self.assertLess(im_clip.width, im_full.width)
            figs = json.loads((out_dir / 'figures.json').read_text('utf-8'))
            self.assertEqual(len(figs), 2)
            self.assertEqual(figs[0]['figure'], '系统登录成功全页界面')
        finally:
            httpd.shutdown()
            httpd.server_close()


if __name__ == '__main__':
    unittest.main()

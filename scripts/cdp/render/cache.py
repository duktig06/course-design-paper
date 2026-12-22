"""Cross-platform persistent cache manager for LibreOffice profiles, PDF renders, and pagination hints.

Uses only Python stdlib (no external lock packages). Safe under concurrent builds via OS file locks
with automatic slot fallback and bounded LRU eviction (default 500 MB).
"""
from __future__ import annotations

import contextlib
import hashlib
import json
import os
import re
import shutil
import sys
import tempfile
import time
import zipfile
from pathlib import Path
from typing import Iterator

DEFAULT_MAX_CACHE_BYTES = 500 * 1024 * 1024  # 500 MB
PROFILE_SLOTS = 8
_VOLATILE_CORE_RE = re.compile(rb'<(?:dcterms:)?(?:created|modified)\b[^>]*>.*?</(?:dcterms:)?(?:created|modified)>', re.S)


def cache_disabled() -> bool:
    return os.environ.get('CDP_NO_CACHE', '').strip().lower() in ('1', 'true', 'yes', 'on')


def get_cache_root() -> Path:
    """Resolve a writable cross-platform cache directory."""
    override = os.environ.get('CDP_CACHE_DIR', '').strip()
    if override:
        base = Path(override).expanduser()
    elif os.name == 'nt':
        local_app = os.environ.get('LOCALAPPDATA') or str(Path.home() / 'AppData' / 'Local')
        base = Path(local_app) / 'course-design-paper' / 'cache'
    else:
        xdg = os.environ.get('XDG_CACHE_HOME', '').strip()
        base = (Path(xdg).expanduser() if xdg else Path.home() / '.cache') / 'course-design-paper'

    try:
        base.mkdir(parents=True, exist_ok=True)
        probe = base / f'.write_probe_{os.getpid()}'
        probe.write_bytes(b'ok')
        probe.unlink(missing_ok=True)
        return base
    except OSError:
        fallback = Path(tempfile.gettempdir()) / 'course-design-paper-cache'
        fallback.mkdir(parents=True, exist_ok=True)
        return fallback


def canonical_docx_hash(docx_path: Path, renderer_sig: str = '') -> str:
    """Compute a deterministic content hash of a DOCX ignoring volatile timestamps in docProps/core.xml."""
    h = hashlib.sha256()
    if renderer_sig:
        h.update(renderer_sig.encode('utf-8'))
        h.update(b'\0')
    with zipfile.ZipFile(docx_path, 'r') as zf:
        for name in sorted(zf.namelist()):
            data = zf.read(name)
            if name == 'docProps/core.xml':
                data = _VOLATILE_CORE_RE.sub(b'', data)
            h.update(name.encode('utf-8'))
            h.update(b'\0')
            h.update(hashlib.sha256(data).digest())
    return h.hexdigest()


def pagination_hint_key(src_draft: dict, base_dir: Path) -> str:
    """Compute a structural key for seeding pass-0 TOC/body_pages pagination hints across edits."""
    title = str(src_draft.get('title', '')).strip()
    headings = [
        str(b.get('h', ''))
        for b in src_draft.get('blocks', [])
        if isinstance(b, dict) and 'h' in b
    ]
    payload = json.dumps(
        {
            'base': str(base_dir.resolve()),
            'title': title,
            'profile': src_draft.get('profile'),
            'headings': headings[:60],
        },
        ensure_ascii=False,
        sort_keys=True,
    )
    return hashlib.sha256(payload.encode('utf-8')).hexdigest()[:24]


def _try_lock_nonblocking(fp) -> bool:
    try:
        if os.name == 'nt':
            import msvcrt
            fp.seek(0)
            msvcrt.locking(fp.fileno(), msvcrt.LK_NBLCK, 1)
            return True
        else:
            import fcntl
            fcntl.flock(fp.fileno(), fcntl.LOCK_EX | fcntl.LOCK_NB)
            return True
    except OSError:
        return False


def _unlock_file(fp) -> None:
    try:
        if os.name == 'nt':
            import msvcrt
            fp.seek(0)
            msvcrt.locking(fp.fileno(), msvcrt.LK_UNLCK, 1)
        else:
            import fcntl
            fcntl.flock(fp.fileno(), fcntl.LOCK_UN)
    except OSError:
        pass


class BuildCache:
    """Manages reusable LibreOffice UserProfile slots, content-addressed PDF cache, and pagination hints."""

    def __init__(self, root: Path | None = None, *, enabled: bool = True, max_bytes: int = DEFAULT_MAX_CACHE_BYTES) -> None:
        self.enabled = enabled and not cache_disabled()
        self.max_bytes = max_bytes
        self.root = (root if root is not None else get_cache_root()) if self.enabled else None
        if self.root is not None:
            for sub in ('pdf', 'hints', 'lo-profiles', 'fontconfig'):
                (self.root / sub).mkdir(parents=True, exist_ok=True)

    @property
    def fontconfig_cache_dir(self) -> Path | None:
        if self.root is None:
            return None
        d = self.root / 'fontconfig'
        d.mkdir(parents=True, exist_ok=True)
        return d

    @contextlib.contextmanager
    def acquire_lo_profile(self, fallback_work: Path) -> Iterator[Path]:
        """Acquire a persistent LibreOffice UserProfile slot with file-lock concurrency protection."""
        if not self.enabled or self.root is None:
            prof = fallback_work / 'profile'
            prof.mkdir(parents=True, exist_ok=True)
            yield prof
            return

        profiles_dir = self.root / 'lo-profiles'
        profiles_dir.mkdir(parents=True, exist_ok=True)
        lock_fp = None
        chosen: Path | None = None
        for idx in range(PROFILE_SLOTS):
            lock_path = profiles_dir / f'slot-{idx}.lock'
            fp = lock_path.open('a+b')
            if _try_lock_nonblocking(fp):
                lock_fp = fp
                chosen = profiles_dir / f'slot-{idx}'
                chosen.mkdir(parents=True, exist_ok=True)
                break
            fp.close()

        if chosen is None:
            prof = fallback_work / 'profile'
            prof.mkdir(parents=True, exist_ok=True)
            yield prof
            return

        try:
            yield chosen
        finally:
            if lock_fp is not None:
                _unlock_file(lock_fp)
                lock_fp.close()

    def _pdf_entry(self, key: str) -> tuple[Path, Path]:
        assert self.root is not None
        bucket = self.root / 'pdf' / key[:2]
        bucket.mkdir(parents=True, exist_ok=True)
        return bucket / f'{key}.pdf', bucket / f'{key}.json'

    def get_pdf(self, key: str, dest: Path) -> str | None:
        """Copy cached PDF into ``dest`` and touch mtime for LRU; returns backend name or ``None``."""
        if not self.enabled or self.root is None:
            return None
        pdf_path, meta_path = self._pdf_entry(key)
        if not pdf_path.is_file() or not meta_path.is_file():
            return None
        try:
            meta = json.loads(meta_path.read_text('utf-8'))
            shutil.copyfile(pdf_path, dest)
            now = time.time()
            os.utime(pdf_path, (now, now))
            os.utime(meta_path, (now, now))
            return str(meta.get('backend', 'LibreOffice'))
        except Exception:
            return None

    def put_pdf(self, key: str, src_pdf: Path, backend: str) -> None:
        """Atomically store a rendered PDF in the content-addressed cache and run LRU eviction."""
        if not self.enabled or self.root is None or not src_pdf.is_file():
            return
        try:
            pdf_path, meta_path = self._pdf_entry(key)
            tmp_pdf = pdf_path.with_suffix(f'.tmp.{os.getpid()}')
            shutil.copyfile(src_pdf, tmp_pdf)
            os.replace(tmp_pdf, pdf_path)
            tmp_meta = meta_path.with_suffix(f'.tmp.{os.getpid()}')
            tmp_meta.write_text(json.dumps({'backend': backend, 'ts': time.time()}), encoding='utf-8')
            os.replace(tmp_meta, meta_path)
            self._evict_lru()
        except Exception:
            pass

    def _evict_lru(self) -> None:
        if self.root is None:
            return
        pdf_root = self.root / 'pdf'
        if not pdf_root.is_dir():
            return
        entries: list[tuple[float, int, Path]] = []
        total = 0
        for p in pdf_root.rglob('*.pdf'):
            try:
                st = p.stat()
                total += st.st_size
                entries.append((st.st_mtime, st.st_size, p))
            except OSError:
                continue
        if total <= self.max_bytes:
            return
        entries.sort(key=lambda item: item[0])  # oldest first
        target = int(self.max_bytes * 0.8)
        for _mtime, size, p in entries:
            if total <= target:
                break
            try:
                p.unlink(missing_ok=True)
                p.with_suffix('.json').unlink(missing_ok=True)
                total -= size
            except OSError:
                continue

    def get_pagination_hint(self, hint_key: str) -> dict | None:
        if not self.enabled or self.root is None:
            return None
        hp = self.root / 'hints' / f'{hint_key}.json'
        if not hp.is_file():
            return None
        try:
            data = json.loads(hp.read_text('utf-8'))
            if isinstance(data, dict) and isinstance(data.get('pages'), dict) and isinstance(data.get('body_pages'), int):
                return {'pages': data['pages'], 'body_pages': data['body_pages']}
        except Exception:
            pass
        return None

    def put_pagination_hint(self, hint_key: str, pages: dict, body_pages: int) -> None:
        if not self.enabled or self.root is None:
            return
        try:
            hp = self.root / 'hints' / f'{hint_key}.json'
            tmp = hp.with_suffix(f'.tmp.{os.getpid()}')
            tmp.write_text(json.dumps({'pages': pages, 'body_pages': body_pages, 'ts': time.time()}), encoding='utf-8')
            os.replace(tmp, hp)
        except Exception:
            pass


def renderer_signature(exe: str | None) -> str:
    """Return a short signature identifying the PDF renderer binary & platform."""
    if not exe:
        return f'wincom:{sys.platform}'
    try:
        st = Path(exe).stat()
        return f'lo:{Path(exe).name}:{st.st_size}:{int(st.st_mtime)}'
    except OSError:
        return f'lo:{exe}'


__all__ = [
    'BuildCache',
    'DEFAULT_MAX_CACHE_BYTES',
    'cache_disabled',
    'canonical_docx_hash',
    'get_cache_root',
    'pagination_hint_key',
    'renderer_signature',
]

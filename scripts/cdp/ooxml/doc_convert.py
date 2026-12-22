"""Transparent legacy ``.doc`` to ``.docx`` template auto-conversion.

Converts older binary ``.doc`` Word templates into a temporary ``.docx`` copy using
local LibreOffice (``soffice --headless --convert-to docx``) or Windows Word/WPS COM,
cleaning up temporary artifacts automatically on exit.
"""
from __future__ import annotations

import contextlib
import os
import subprocess
import tempfile
from pathlib import Path
from typing import Iterator

from doctor import find_soffice


def is_legacy_doc(path: Path | str) -> bool:
    return Path(path).suffix.lower() == '.doc'


def convert_doc_to_docx(src_doc: Path, out_dir: Path, timeout: int = 120) -> Path:
    """Convert a legacy ``.doc`` file into ``out_dir/<stem>.docx`` using LibreOffice or WinCOM."""
    src_doc = Path(src_doc).resolve()
    if not src_doc.is_file():
        raise FileNotFoundError(f'找不到模板文件: {src_doc}')
    out_dir = Path(out_dir).resolve()
    out_dir.mkdir(parents=True, exist_ok=True)
    target = out_dir / (src_doc.stem + '.docx')

    exe, _ = find_soffice()
    if exe:
        prof = out_dir / 'lo_profile'
        prof.mkdir(parents=True, exist_ok=True)
        res = subprocess.run(
            [
                exe,
                '--headless',
                '--norestore',
                '--nolockcheck',
                '-env:UserInstallation=' + prof.as_uri(),
                '--convert-to',
                'docx',
                '--outdir',
                str(out_dir),
                str(src_doc),
            ],
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
            text=True,
            encoding='utf-8',
            errors='replace',
            timeout=timeout,
        )
        if res.returncode == 0 and target.is_file():
            return target
        raise RuntimeError(
            f'LibreOffice 转换老格式 .doc 模板失败: {(res.stderr or res.stdout).strip()[:300]}'
        )

    if os.name == 'nt':
        from cdp.render.win_com import convert_doc_com, find_win_office_com
        if find_win_office_com():
            convert_doc_com(src_doc, target, timeout=timeout)
            if target.is_file():
                return target

    raise RuntimeError(
        '检测到老格式 .doc 模板，但当前环境未找到 LibreOffice 或 Windows Word/WPS COM 转换器。'
        '请先在 Microsoft Word / WPS 中将该模板「另存为 .docx」，或安装 LibreOffice 后重试。'
    )


@contextlib.contextmanager
def resolve_docx_input(path: Path | str) -> Iterator[Path]:
    """Yield ``path`` directly for ``.docx``, or a temporary converted ``.docx`` for legacy ``.doc``."""
    p = Path(path)
    if not is_legacy_doc(p):
        yield p
        return
    with tempfile.TemporaryDirectory(prefix='cdp_doc_conv_') as tmp:
        converted = convert_doc_to_docx(p, Path(tmp))
        yield converted


__all__ = ['convert_doc_to_docx', 'is_legacy_doc', 'resolve_docx_input']

"""Offline capability inventory and degradation-tier detector.
Does not run external installers or modify settings. Safe on Python 3.8+."""
import json
import os
import platform
from importlib.metadata import PackageNotFoundError, version
from pathlib import Path
import shutil
import sys


def find_soffice():
    override = os.environ.get("SOFFICE")
    if override:
        resolved = shutil.which(override) or (override if Path(override).is_file() else None)
        return resolved, not bool(resolved)
    found = shutil.which("soffice") or shutil.which("libreoffice")
    if found:
        return found, False
    for candidate in (
        "/Applications/LibreOffice.app/Contents/MacOS/soffice",
        "/opt/homebrew/bin/soffice",
        "/usr/local/bin/soffice",
        "/usr/bin/soffice",
        "/snap/bin/libreoffice",
        "C:\\Program Files\\LibreOffice\\program\\soffice.exe",
        "C:\\Program Files (x86)\\LibreOffice\\program\\soffice.exe",
    ):
        if Path(candidate).is_file():
            return candidate, False
    return None, False


def _detect_cjk_fonts():
    font_groups = {
        "songti": (
            "/System/Library/Fonts/Supplemental/Songti.ttc",
            "/Library/Fonts/Songti.ttc",
            "C:\\Windows\\Fonts\\simsun.ttc",
            "C:\\Windows\\Fonts\\simsunb.ttf",
            "/usr/share/fonts/opentype/noto/NotoSerifCJK-Regular.ttc",
            "/usr/share/fonts/noto-cjk/NotoSerifCJK-Regular.ttc",
        ),
        "heiti": (
            "/System/Library/Fonts/STHeiti Light.ttc",
            "/System/Library/Fonts/STHeiti Medium.ttc",
            "/System/Library/Fonts/PingFang.ttc",
            "C:\\Windows\\Fonts\\simhei.ttf",
            "C:\\Windows\\Fonts\\msyh.ttc",
            "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc",
            "/usr/share/fonts/noto-cjk/NotoSansCJK-Regular.ttc",
            "/usr/share/fonts/truetype/wqy/wqy-zenhei.ttc",
        ),
        "kaiti": (
            "/System/Library/Fonts/Supplemental/Kaiti.ttc",
            "C:\\Windows\\Fonts\\simkai.ttf",
        ),
        "fangsong": (
            "/System/Library/Fonts/Supplemental/STFangsong.ttf",
            "C:\\Windows\\Fonts\\simfang.ttf",
        ),
    }
    found = {}
    first = None
    for family, paths in font_groups.items():
        hit = next((p for p in paths if Path(p).is_file()), None)
        found[family] = hit
        if hit and first is None:
            first = hit
    if first is None:
        for fallback in (
            "/System/Library/Fonts/PingFang.ttc",
            "/usr/share/fonts/truetype/wqy/wqy-microhei.ttc",
        ):
            if Path(fallback).is_file():
                first = fallback
                break
    return first, found


def venv_python(base):
    return Path(base) / ("Scripts/python.exe" if os.name == "nt" else "bin/python")


def python_candidates(*, versioned_only=False):
    names = ("python3.13", "python3.12", "python3.11", "python3.10")
    if not versioned_only:
        names += ("python3", "python")
    candidates = []
    for name in names:
        hit = shutil.which(name)
        if hit and hit not in candidates:
            candidates.append(hit)
    for extra in (
        "/opt/homebrew/bin/python3.12",
        "/opt/homebrew/bin/python3.11",
        "/usr/local/bin/python3.12",
        "/usr/local/bin/python3.11",
    ):
        if Path(extra).is_file() and extra not in candidates:
            candidates.append(extra)
    return candidates


def _compute_tier(py_ok, packages, renderer, cjk_font, node):
    core_ok = py_ok and all(packages.get(p) for p in ("python-docx", "lxml", "Pillow"))
    render_ok = core_ok and bool(packages.get("pypdfium2")) and bool(renderer) and bool(cjk_font)
    if render_ok:
        tier = 3
        tier_label = "Tier 3（完整自动化：Word生成 + 多轮分页渲染 + 目录页码回填 + 三线表矢量核验）"
    elif core_ok:
        tier = 2
        tier_label = "Tier 2（Word读写与质检：可生成可编辑Word、批注修订、模板提取与格式验收；分页需在 Word/WPS 更新域）"
    elif py_ok:
        tier = 1
        tier_label = "Tier 1（纯标准库：可用脚手架/Markdown导入、引文对账、文风体检、续写管理；缺 python-docx 等依赖）"
    else:
        tier = 1
        tier_label = "Tier 1（当前 Python < 3.10：请切换 Python 3.10+ 或使用 setup_env.py 创建独立虚拟环境）"

    capabilities = {
        "outline_writing_review": True,
        "markdown_import_and_citations": py_ok,
        "docx_build_and_edit": core_ok,
        "template_rule_extraction": core_ok,
        "compliance_report": core_ok,
        "auto_pagination_preview": render_ok,
        "excel_rubric_parsing": py_ok and bool(packages.get("openpyxl")),
        "web_screenshot_capture": bool(node),
    }
    return tier, tier_label, capabilities


def inspect():
    packages = {}
    for name in ("python-docx", "lxml", "Pillow", "pypdfium2", "openpyxl"):
        try:
            packages[name] = version(name)
        except PackageNotFoundError:
            packages[name] = None
    renderer, invalid_soffice = find_soffice()
    cjk_font, cjk_fonts = _detect_cjk_fonts()
    py_ok = sys.version_info >= (3, 10)
    node = shutil.which("node")
    uv = shutil.which("uv")
    launcher = shutil.which("py")
    tier, tier_label, capabilities = _compute_tier(py_ok, packages, renderer, cjk_font, node)
    sys_name = platform.system()
    os_key = "macos" if sys_name == "Darwin" else ("windows" if sys_name == "Windows" else "linux")

    missing = []
    if not py_ok:
        missing.append("python>=3.10")
    for pkg in ("python-docx", "lxml", "Pillow", "pypdfium2"):
        if not packages.get(pkg):
            missing.append(pkg)
    if not renderer:
        missing.append("libreoffice")
    if not cjk_font:
        missing.append("cjk_fonts")

    return dict(
        os=os_key,
        platform=platform.platform(),
        arch=platform.machine(),
        python=sys.version.split()[0],
        python_executable=sys.executable,
        python_supported=py_ok,
        in_venv=sys.prefix != sys.base_prefix,
        alt_pythons=python_candidates() + ([launcher] if launcher else []),
        packages=packages,
        soffice=renderer,
        invalid_soffice=invalid_soffice,
        cjk_font=cjk_font,
        cjk_fonts=cjk_fonts,
        pandoc=shutil.which("pandoc"),
        node=node,
        uv=uv,
        tier=tier,
        tier_label=tier_label,
        capabilities=capabilities,
        missing=missing,
    )


if __name__ == "__main__":
    for _stream in (sys.stdout, sys.stderr):
        if hasattr(_stream, "reconfigure"):
            try: _stream.reconfigure(encoding="utf-8", errors="replace")
            except Exception: pass
    print(json.dumps(inspect(), ensure_ascii=False))

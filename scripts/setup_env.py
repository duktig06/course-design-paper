"""Cross-platform first-run environment checker, opt-in isolated .venv installer,
and synthetic Word verification helper. Safe on Python 3.8+ (pure stdlib)."""
import argparse
import json
import os
from pathlib import Path
import platform
import shutil
import subprocess
import sys
import tempfile

SCRIPT_DIR = Path(__file__).resolve().parent
REQ_FILE = SCRIPT_DIR / "requirements.txt"

import doctor


def _os_install_hints(os_key, missing, uv_path):
    hints = {}
    if "python>=3.10" in missing:
        if uv_path:
            hints["python"] = "uv python install 3.12"
        elif os_key == "macos":
            hints["python"] = "brew install python@3.12"
        elif os_key == "windows":
            hints["python"] = "winget install Python.Python.3.12"
        else:
            hints["python"] = "sudo apt-get update && sudo apt-get install -y python3.12 python3.12-venv"

    py_pkgs = [p for p in ("python-docx", "lxml", "Pillow", "pypdfium2") if p in missing]
    if py_pkgs:
        if uv_path:
            hints["python_packages"] = f'uv venv .venv --python 3.12 && uv pip install --python .venv -r "{REQ_FILE}"'
        elif os_key == "windows":
            hints["python_packages"] = f'py -3 -m venv .venv && .\\.venv\\Scripts\\python.exe -m pip install -r "{REQ_FILE}"'
        else:
            hints["python_packages"] = f'python3 -m venv .venv && .venv/bin/python -m pip install -r "{REQ_FILE}"'

    if "libreoffice" in missing:
        if os_key == "macos":
            hints["libreoffice"] = "brew install --cask libreoffice"
        elif os_key == "windows":
            hints["libreoffice"] = "winget install TheDocumentFoundation.LibreOffice"
        else:
            hints["libreoffice"] = "sudo apt-get update && sudo apt-get install -y --no-install-recommends libreoffice-writer"

    if "cjk_fonts" in missing:
        if os_key == "linux":
            hints["cjk_fonts"] = "sudo apt-get install -y fonts-noto-cjk"
        elif os_key == "macos":
            hints["cjk_fonts"] = "macOS 自带 Songti SC / Heiti SC，如缺宋体请在字体册中启用华文宋体"
        else:
            hints["cjk_fonts"] = "Windows 自带宋体/黑体，如精简系统缺失请安装中文字体包"

    return hints


def _venv_python(venv_dir):
    if platform.system() == "Windows":
        return venv_dir / "Scripts" / "python.exe"
    return venv_dir / "bin" / "python"


def _find_py310_or_newer():
    if sys.version_info >= (3, 10):
        return sys.executable
    for name in ("python3.13", "python3.12", "python3.11", "python3.10"):
        p = shutil.which(name)
        if p:
            return p
    for extra in (
        "/opt/homebrew/bin/python3.12",
        "/opt/homebrew/bin/python3.11",
        "/usr/local/bin/python3.12",
        "/usr/local/bin/python3.11",
    ):
        if Path(extra).is_file():
            return extra
    return None


def install_venv(venv_dir, with_excel=False):
    """Create or reuse an isolated .venv and install required Python packages (never touches global Python)."""
    venv_dir = Path(venv_dir).resolve()
    uv = shutil.which("uv")
    steps = []
    py_exe = _venv_python(venv_dir)

    if not py_exe.is_file():
        if uv:
            cmd = [uv, "venv", str(venv_dir), "--python", "3.12"]
            res = subprocess.run(cmd, stdout=subprocess.PIPE, stderr=subprocess.STDOUT, text=True, timeout=180)
            if res.returncode != 0:
                # Fallback to any available python via uv
                cmd = [uv, "venv", str(venv_dir)]
                res = subprocess.run(cmd, stdout=subprocess.PIPE, stderr=subprocess.STDOUT, text=True, timeout=180)
            steps.append(dict(step="create_venv", cmd=cmd, returncode=res.returncode, output=res.stdout[-500:]))
            if res.returncode != 0:
                return dict(ok=False, venv=str(venv_dir), steps=steps, error="创建虚拟环境失败")
        else:
            base_py = _find_py310_or_newer()
            if not base_py:
                return dict(ok=False, venv=str(venv_dir), steps=steps, error="未找到 Python 3.10+ 解释器，请先按 install_hints 安装 Python 3.12 或 uv")
            cmd = [base_py, "-m", "venv", str(venv_dir)]
            res = subprocess.run(cmd, stdout=subprocess.PIPE, stderr=subprocess.STDOUT, text=True, timeout=180)
            steps.append(dict(step="create_venv", cmd=cmd, returncode=res.returncode, output=res.stdout[-500:]))
            if res.returncode != 0:
                return dict(ok=False, venv=str(venv_dir), steps=steps, error="创建虚拟环境失败")

    if not py_exe.is_file():
        return dict(ok=False, venv=str(venv_dir), steps=steps, error="虚拟环境缺少 Python 可执行文件")

    if uv:
        cmd = [uv, "pip", "install", "--python", str(py_exe), "-r", str(REQ_FILE)]
        if with_excel:
            cmd.append("openpyxl")
    else:
        cmd = [str(py_exe), "-m", "pip", "install", "-r", str(REQ_FILE)]
        if with_excel:
            cmd.append("openpyxl")
    res = subprocess.run(cmd, stdout=subprocess.PIPE, stderr=subprocess.STDOUT, text=True, timeout=300)
    steps.append(dict(step="install_packages", cmd=cmd, returncode=res.returncode, output=res.stdout[-800:]))
    if res.returncode != 0:
        return dict(ok=False, venv=str(venv_dir), python=str(py_exe), steps=steps, error="依赖安装失败（如处于无网或受限环境，将自动降级为 Tier 1/Tier 0）")
    return dict(ok=True, venv=str(venv_dir), python=str(py_exe), steps=steps)


def verify_environment(py_exe=None):
    """Run an end-to-end synthetic Word build, OOXML check, compliance check, and optional LibreOffice preview."""
    py = str(py_exe or sys.executable)
    checks = {}
    with tempfile.TemporaryDirectory(prefix="cdp_env_verify_") as tmp:
        root = Path(tmp)
        # 1) Inspect doctor with target python
        doc_res = subprocess.run(
            [py, "-B", "-X", "utf8", str(SCRIPT_DIR / "doctor.py")],
            stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True, timeout=60,
        )
        if doc_res.returncode != 0:
            return dict(ok=False, python=py, error="doctor.py 运行失败: " + doc_res.stderr)
        env_info = json.loads(doc_res.stdout)
        checks["doctor"] = dict(tier=env_info["tier"], tier_label=env_info["tier_label"], missing=env_info["missing"])

        if not env_info["capabilities"]["docx_build_and_edit"]:
            return dict(ok=False, python=py, degraded_tier=env_info["tier"], checks=checks,
                        note="核心 Word 依赖未就绪，已自动降级，可使用纯文本写作与标准库脚本")

        # 2) Build synthetic test Word docx using preset
        draft_path = root / "verify_draft.json"
        docx_path = root / "verify_test.docx"
        draft_obj = {
            "profile": "teacher",
            "document_type": "毕业论文",
            "stage": "complete",
            "title": "环境自检合成样稿",
            "meta": {"name": "合成样例"},
            "abstract": "本样稿仅用于自动环境配置后的排版验证。",
            "keywords": ["环境验证", "排版测试", "三线表"],
            "abstract_en": "This synthetic sample verifies automated Word generation and formatting.",
            "keywords_en": ["Environment", "Formatting", "Verification"],
            "blocks": [
                {"h": "1　环境测试"},
                "本段落用于核验宋体小四与固定行距。",
                {
                    "table": "环境检查样例表",
                    "lead": "各项测试结果见{ref}。",
                    "widths": [2, 3],
                    "rows": [["项目", "结果"], ["OOXML", "通过"]],
                    "note": "本表为环境自检合成样例。",
                    "analysis": "由{ref}可见表格渲染与注释格式正常。",
                },
            ],
            "claims": [{"text": "本段落用于核验宋体小四与固定行距", "basis": "provided", "evidence": "环境自检脚本内置样例"}],
            "teacher": {
                "rules": [
                    {
                        "source": "环境自检规范",
                        "set": {
                            "cover": True,
                            "toc": True,
                            "toc_page_num": "roman_restart",
                            "show_total": True,
                            "margins": [3, 2.5, 3, 2],
                            "header": "环境自检页眉",
                            "abstract_layout": "separate",
                            "abstract_page_num": "roman",
                            "body": {"cn": "宋体", "pt": 12, "exact": 22, "indent": 24},
                            "table_header": {"cn": "宋体", "pt": 10.5, "bold": False},
                            "table_note": {"cn": "宋体", "pt": 9},
                        },
                    }
                ],
                "criteria": [
                    {"source": "环境自检", "item": "基础生成", "status": "verified", "where": "本段落用于核验宋体小四与固定行距", "evidence": "自动验证通过"}
                ],
                "decisions": [],
                "unresolved": [],
            },
        }
        draft_path.write_text(json.dumps(draft_obj, ensure_ascii=False, indent=2), encoding="utf-8")

        r1 = subprocess.run(
            [py, "-B", "-X", "utf8", str(SCRIPT_DIR / "report.py"), str(draft_path), str(docx_path), "--draft-only"],
            stdout=subprocess.PIPE, stderr=subprocess.STDOUT, text=True, timeout=120,
        )
        checks["build_docx"] = dict(ok=r1.returncode == 0 and docx_path.is_file(), output=r1.stdout.strip())
        if not checks["build_docx"]["ok"]:
            return dict(ok=False, python=py, checks=checks, error="测试 Word 生成失败")

        # 3) OOXML validate
        r2 = subprocess.run(
            [py, "-B", "-X", "utf8", str(SCRIPT_DIR / "template.py"), str(docx_path), "--validate"],
            stdout=subprocess.PIPE, stderr=subprocess.STDOUT, text=True, timeout=60,
        )
        checks["ooxml_validate"] = dict(ok=r2.returncode == 0, output=r2.stdout.strip())

        # 4) Compliance report check
        r3 = subprocess.run(
            [py, "-B", "-X", "utf8", str(SCRIPT_DIR / "compliance_report.py"), str(docx_path), "--draft", str(draft_path)],
            stdout=subprocess.PIPE, stderr=subprocess.STDOUT, text=True, timeout=60,
        )
        comp_ok = False
        try:
            comp_data = json.loads(r3.stdout)
            comp_ok = comp_data["summary_counts"]["FAIL"] <= 1  # draft-only has uncached TOC
            checks["compliance_report"] = dict(ok=comp_ok, summary_counts=comp_data["summary_counts"])
        except Exception:
            checks["compliance_report"] = dict(ok=False, output=r3.stdout[:400])

        # 5) Optional LibreOffice full pagination verification
        if env_info["capabilities"]["auto_pagination_preview"]:
            out_dir = root / "preview_check"
            r4 = subprocess.run(
                [py, "-B", "-X", "utf8", str(SCRIPT_DIR / "preview.py"), str(draft_path), str(out_dir)],
                stdout=subprocess.PIPE, stderr=subprocess.STDOUT, text=True, timeout=180,
            )
            checks["libreoffice_preview"] = dict(ok=r4.returncode == 0 and (out_dir / "report.docx").is_file(), output=r4.stdout.strip()[-400:])
        else:
            checks["libreoffice_preview"] = dict(ok=None, skipped=True, reason="未检测到 LibreOffice 或 pypdfium2，已自动降级为 Tier 2（Word/WPS 中更新目录即可）")

        all_ok = checks["build_docx"]["ok"] and checks["ooxml_validate"]["ok"] and (checks["libreoffice_preview"].get("ok") is not False)
        return dict(ok=all_ok, python=py, tier=env_info["tier"], tier_label=env_info["tier_label"], checks=checks)


if __name__ == "__main__":
    if hasattr(sys.stdout, "reconfigure"):
        try: sys.stdout.reconfigure(encoding="utf-8", errors="replace")
        except Exception: pass
    ap = argparse.ArgumentParser(description="Cross-platform environment check, opt-in venv setup, and synthetic Word verification.")
    ap.add_argument("--check", action="store_true", help="Read-only environment audit and OS-specific install plan (default)")
    ap.add_argument("--install", action="store_true", help="Create/reuse an isolated .venv and install Python dependencies (requires user authorization)")
    ap.add_argument("--venv", type=Path, default=Path(".venv"), help="Target isolated virtual environment path (default: ./.venv)")
    ap.add_argument("--with-excel", action="store_true", help="Also install openpyxl for Excel grading rubrics")
    ap.add_argument("--verify", action="store_true", help="Generate and verify a synthetic Word document in a temporary directory")
    ap.add_argument("--python", type=Path, help="Explicit Python executable to use for --verify")
    args = ap.parse_args()

    if not (args.install or args.verify):
        args.check = True

    result = {}
    target_py = str(args.python) if args.python else None

    if args.check:
        info = doctor.inspect()
        result["environment"] = info
        result["install_hints"] = _os_install_hints(info["os"], info["missing"], info["uv"])

    if args.install:
        inst = install_venv(args.venv, with_excel=args.with_excel)
        result["install"] = inst
        if not inst["ok"]:
            print(json.dumps(result, ensure_ascii=False, indent=2))
            raise SystemExit(1)
        target_py = inst["python"]

    if args.verify:
        if not target_py and args.venv and _venv_python(args.venv).is_file():
            target_py = str(_venv_python(args.venv))
        ver = verify_environment(target_py)
        result["verify"] = ver
        print(json.dumps(result, ensure_ascii=False, indent=2))
        raise SystemExit(0 if ver["ok"] else 1)

    print(json.dumps(result, ensure_ascii=False, indent=2))

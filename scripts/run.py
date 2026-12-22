"""Zero-dependency universal launcher and one-shot build pipeline for any OS and any Agent.
Automatically locates an isolated .venv or Python 3.10+ interpreter, forces UTF-8 I/O
(eliminating Windows GBK crashes), and provides a single high-level `build` command."""
import argparse
import json
import os
from pathlib import Path
import subprocess
import sys

if __name__ == "__main__":
    sys.dont_write_bytecode = True

import doctor

SCRIPT_DIR = Path(__file__).resolve().parent
SKILL_ROOT = SCRIPT_DIR.parent


def _force_utf8():
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            try:
                stream.reconfigure(encoding="utf-8", errors="replace")
            except Exception:
                pass


def _probe_python(exe, need_docx=False):
    exe = str(exe)
    code = (
        "import sys; ok = sys.version_info >= (3, 10)"
        + ("; import docx, lxml, PIL" if need_docx else "")
        + "; raise SystemExit(0 if ok else 1)"
    )
    try:
        res = subprocess.run([exe, "-B", "-c", code], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=15)
        return res.returncode == 0
    except Exception:
        return False


def _current_python_ok(need_docx=False):
    if sys.version_info < (3, 10):
        return False
    if not need_docx:
        return True
    try:
        import docx  # noqa: F401
        import lxml  # noqa: F401
        import PIL  # noqa: F401
        return True
    except ImportError:
        return False


def find_best_python(need_docx=True):
    """Locate the best Python interpreter (preferring current interpreter if ready, then isolated .venv)."""
    if not os.environ.get("CDP_PYTHON") and _current_python_ok(need_docx=need_docx):
        return sys.executable, need_docx or _current_python_ok(need_docx=True)
    candidates = []
    override = os.environ.get("CDP_PYTHON")
    if override:
        candidates.append(override)
    for base in (Path.cwd() / ".venv", SKILL_ROOT / ".venv", Path.cwd().parent / ".venv"):
        vp = doctor.venv_python(base)
        if vp.is_file():
            candidates.append(str(vp))
    candidates.append(sys.executable)
    candidates = list(dict.fromkeys(candidates + doctor.python_candidates()))

    if need_docx:
        for exe in candidates:
            if _probe_python(exe, need_docx=True):
                return exe, True
    for exe in candidates:
        if _probe_python(exe, need_docx=False):
            return exe, False
    return sys.executable, False


def _exec_script(py_exe, script_name, extra_args, capture=False, timeout=300):
    env = os.environ.copy()
    env["PYTHONUTF8"] = "1"
    env["PYTHONDONTWRITEBYTECODE"] = "1"
    cmd = [py_exe, "-B", "-X", "utf8", str(SCRIPT_DIR / script_name), *extra_args]
    if capture:
        return subprocess.run(cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True, encoding="utf-8", errors="replace", env=env, timeout=timeout)
    return subprocess.run(cmd, env=env, timeout=timeout)


def _resolve_out_dir(out_dir: Path, overwrite: bool, auto_version: bool) -> Path | None:
    if not out_dir.exists():
        return out_dir
    if overwrite:
        import shutil
        shutil.rmtree(out_dir)
        return out_dir
    if auto_version:
        n = 2
        while True:
            cand = out_dir.with_name(f"{out_dir.name}-{n}")
            if not cand.exists():
                return cand
            n += 1
    return None


def _prepare_markdown_ir(md_path: Path, py_exe: str, out_dir: Path, preset: str | None) -> tuple[Path | None, str | None]:
    """Compile a Markdown-First manuscript into a temporary internal IR JSON inside md_path.parent."""
    import tempfile
    tmp_ir = md_path.parent / f".cdp_ir_{md_path.stem}_{os.getpid()}.json"
    init_args = ["--from-md", str(md_path), "--output", str(tmp_ir)]
    if preset:
        init_args.extend(["--preset", preset])
    res = _exec_script(py_exe, "init_draft.py", init_args, capture=True)
    if res.returncode != 0 or not tmp_ir.is_file():
        return None, (res.stdout + "\n" + res.stderr).strip()[-800:]
    return tmp_ir, None


def run_build_pipeline(args):
    from diagnostics import emit_error
    draft = Path(args.draft).resolve()
    raw_out = Path(args.out).resolve()
    if not draft.is_file():
        return emit_error(f"找不到草稿文件: {draft}", code="FILE_NOT_FOUND", location=str(draft), fix_hint="确认 .json 或 .md 路径是否正确")
    out_dir = _resolve_out_dir(raw_out, overwrite=bool(args.overwrite), auto_version=bool(args.auto_version))
    if out_dir is None:
        return emit_error(
            f"输出目录已存在: {raw_out}",
            code="OUTPUT_EXISTS",
            location=str(raw_out),
            fix_hint="请换用新目录名，或传入 --overwrite 覆盖 / --auto-version 自动递增目录名",
        )

    template = Path(args.template).resolve() if args.template else None
    if bool(template) != (args.keep_front or args.keep_back):
        return emit_error("--template 需与 --keep-front 或 --keep-back 一起使用", code="INVALID_ARGS", location="build", fix_hint="同时传入 --template 和 --keep-front/--keep-back", exit_code=2)
    if template and not template.is_file():
        return emit_error(f"找不到学校模板文件: {template}", code="FILE_NOT_FOUND", location=str(template), fix_hint="核对学校模板 .docx 路径")
    merges = (
        ("front", args.keep_front, "--front-until", args.front_until, "已保留学校模板前置封面与声明页"),
        ("back", args.keep_back, "--back-from", args.back_from, "已保留学校模板末页评审表/附页"),
    )
    for side, keep, option, index, _ in merges:
        if index is not None and (not keep or index < 1):
            return emit_error(f"{option} 需配合 --keep-{side} 使用，且从 1 开始", code="INVALID_ARGS", location="build", fix_hint=f"同时传入 --keep-{side} 与正整数索引", exit_code=2)

    py_exe, has_docx = find_best_python(need_docx=True)
    doc_probe = _exec_script(py_exe, "doctor.py", [], capture=True)
    if doc_probe.returncode != 0:
        return emit_error("环境探测失败: " + doc_probe.stderr, code="DOCTOR_FAILED", location="doctor")
    env_info = json.loads(doc_probe.stdout)
    tier = env_info.get("tier", 1)

    if not has_docx or not env_info["capabilities"]["docx_build_and_edit"]:
        print(json.dumps({
            "ok": False,
            "code": "MISSING_DOCX_DEPS",
            "severity": "error",
            "location": "environment",
            "tier": tier,
            "tier_label": env_info.get("tier_label"),
            "message": "当前环境缺少 Word 生成依赖（python-docx/lxml/Pillow）或 Python < 3.10",
            "error": "当前环境缺少 Word 生成依赖（python-docx/lxml/Pillow）或 Python < 3.10",
            "fix_hint": "python scripts/run.py setup --install --venv .venv --verify",
            "next_actions": [
                "先征得用户同意，然后运行: python scripts/run.py setup --install --venv .venv --verify",
                "若环境无法安装依赖，请自动降级为 Tier 1/Tier 0：交付 Markdown 正文、引文核对结果与手工排版清单。",
            ],
        }, ensure_ascii=False, indent=2))
        return 2

    compiled_md_ir = None
    if draft.suffix.lower() == ".md":
        compiled_md_ir, md_err = _prepare_markdown_ir(draft, py_exe, out_dir, args.preset)
        if md_err or compiled_md_ir is None:
            return emit_error(f"Markdown 编译为内部 IR 失败: {md_err}", code="MD_COMPILE_ERROR", location=str(draft), fix_hint="检查 Markdown 表格/代码块/公式闭合与 frontmatter 字段")
        draft = compiled_md_ir

    try:
        return _run_build_from_ir(args, draft, out_dir, template, merges, py_exe, tier, compiled_md_ir is not None)
    finally:
        if compiled_md_ir is not None and compiled_md_ir.exists():
            compiled_md_ir.unlink(missing_ok=True)


def _run_build_from_ir(args, draft, out_dir, template, merges, py_exe, tier, from_markdown=False):

    used_preview = False
    layout_path = None
    built_docx = None
    build_stderr = ""

    if tier >= 3 and not args.draft_only:
        res = _exec_script(py_exe, "preview.py", [str(draft), str(out_dir)], capture=True)
        used_preview = True
        layout_path = out_dir / "layout.json"
        if layout_path.is_file():
            stats = json.loads(layout_path.read_text("utf-8"))
            built_docx = out_dir / stats.get("document", "draft.docx")
        else:
            build_stderr = (res.stdout + "\n" + res.stderr).strip()
            print(json.dumps({"ok": False, "tier": tier, "stage": "preview", "error": build_stderr[-1000:]}, ensure_ascii=False, indent=2))
            return 1
    else:
        out_dir.mkdir(parents=True, exist_ok=False)
        built_docx = out_dir / "draft.docx"
        res = _exec_script(py_exe, "report.py", [str(draft), str(built_docx), "--draft-only"], capture=True)
        if res.returncode != 0 or not built_docx.is_file():
            print(json.dumps({"ok": False, "tier": tier, "stage": "report", "error": (res.stdout + "\n" + res.stderr).strip()[-1000:]}, ensure_ascii=False, indent=2))
            return 1

    final_docx = built_docx
    merge_notes = []
    for side, keep, option, index, note in merges:
        if not keep:
            continue
        dest = out_dir / ("with_front.docx" if side == "front" and args.keep_back else "final_merged.docx")
        merge_args = [str(template), f"--merge-{side}", str(final_docx), "--output", str(dest)]
        if index is not None:
            merge_args.extend([option, str(index)])
        mr = _exec_script(py_exe, "template.py", merge_args, capture=True)
        if mr.returncode != 0 or not dest.is_file():
            error = (mr.stdout + "\n" + mr.stderr).strip()[-800:]
            print(json.dumps({"ok": False, "stage": f"merge_{side}", "error": error}, ensure_ascii=False, indent=2))
            return 1
        final_docx = dest
        merge_notes.append(note)

    # Run unified check_all + compliance report on built_docx (and OOXML check on merged copy if merged)
    report_name = Path(args.report_name).name if args.report_name else "compliance-report.md"
    comp_md = out_dir / report_name
    check_args = [str(built_docx), "--draft", str(draft), "--compliance-md", str(comp_md), "--summary"]
    if layout_path and layout_path.is_file():
        check_args.extend(["--layout", str(layout_path)])
    if args.preset:
        check_args.extend(["--preset", args.preset])
    chk = _exec_script(py_exe, "check_all.py", check_args, capture=True)
    try:
        chk_data = json.loads(chk.stdout)
    except json.JSONDecodeError:
        chk_data = {"passed": False, "blocking_errors": ["check_all 输出解析失败: " + (chk.stdout + chk.stderr)[:400]], "next_actions": []}

    merged_ooxml_ok = None
    if final_docx != built_docx:
        vr = _exec_script(py_exe, "template.py", [str(final_docx), "--validate"], capture=True)
        merged_ooxml_ok = vr.returncode == 0

    errors = chk_data.get("blocking_errors", [])
    counts = chk_data.get("summary_counts")
    if merged_ooxml_ok is False:
        errors.insert(0, "合并副本 OOXML 校验失败，请检查模板和合并边界")
        if counts:
            counts["blocking_errors"] += 1
    effective_tier = tier if used_preview else min(tier, 2)
    summary = {
        "ok": chk.returncode == 0 and bool(chk_data.get("passed")) and merged_ooxml_ok is not False,
        "tier": effective_tier,
        "detected_tier": tier,
        "effective_tier": effective_tier,
        "output_docx": str(final_docx),
        "compliance_report_md": str(comp_md) if comp_md.is_file() else None,
        "blocking_errors": errors,
        "diagnostics": chk_data.get("diagnostics", []),
        "next_actions": chk_data.get("next_actions", []),
    }
    if args.compact:
        summary.update(
            counts=counts,
            blocking_errors=errors[:12],
            diagnostics=[d for d in summary["diagnostics"] if d.get("severity") == "error"][:10],
            next_actions=summary["next_actions"][:5],
        )
    else:
        summary.update(
            used_libreoffice_preview=used_preview,
            python_used=py_exe,
            built_docx=str(built_docx),
            merge_notes=merge_notes,
            merged_ooxml_ok=merged_ooxml_ok,
            compliance_summary=chk_data.get("compliance_summary"),
            summary_counts=counts,
            warnings=chk_data.get("warnings", []),
        )
    print(json.dumps(summary, ensure_ascii=False, indent=None if args.compact else 2))
    return 0 if summary["ok"] else 1


SCRIPT_MAP = {
    "doctor": ("doctor.py", False),
    "setup": ("setup_env.py", False),
    "presets": ("presets.py", False),
    "init": ("init_draft.py", False),
    "check": ("check_all.py", True),
    "compliance": ("compliance_report.py", True),
    "preview": ("preview.py", True),
    "report": ("report.py", True),
    "template": ("template.py", True),
    "sanitize": ("sanitize.py", True),
    "exec": ("runner.py", False),
    "cite": ("cite.py", False),
    "bib": ("biblib.py", False),
    "formula": ("native.py", True),
    "manuscript": ("manuscript.py", False),
    "session": ("session.py", False),
    "selftest": ("selftest.py", True),
    "compat": ("compat_harness.py", False),
}


def main():
    _force_utf8()
    if len(sys.argv) < 2 or sys.argv[1] in ("-h", "--help"):
        print(
            "用法: python scripts/run.py <子命令> [参数...]\n"
            "可用子命令:\n"
            "  setup       环境检查与经授权的独立虚拟环境安装/自检\n"
            "  doctor      只读环境与能力层级探测 (Tier 1-3)\n"
            "  presets     查看或生成高校格式规则预设 (hutb-thesis/gb-thesis 等)\n"
            "  init        生成草稿 JSON 或导入 Markdown (--from-md / --preset)\n"
            "  extract     从任意高校 Word 模板提取格式规则\n"
            "  build       一键流水线：生成/分页 + 可选保留学校封面/末页 + 综合质检 + 格式验收报告（支持 --compact 省上下文）\n"
            "  check       运行一键质检 (check_all.py，支持 --compact)\n"
            "  compliance  生成逐项格式验收对比报告 (compliance_report.py)\n"
            "  formula     严格 LaTeX 公式语法检查与从 DOCX 提取保留的公式源码 (native.py)\n"
            "  bib         跨论文个人文献库、BibTeX 双向导入导出、格式一键切换、版本识别与反向引用查询 (biblib.py)\n"
            "  template    扫描、批注、修订、清理或合并模板\n"
            "  sanitize    一键清理 DOCX 作者/扩展属性、图片 EXIF 与本地路径痕迹\n"
            "  exec        运行经审核的课设命令并生成含 SHA-256 的 run-evidence.json (runner.py)\n"
            "  cite / manuscript / session / selftest / compat\n"
        )
        return 0

    cmd = sys.argv[1]
    rest = sys.argv[2:]

    if cmd == "build":
        ap = argparse.ArgumentParser(prog="run.py build", description="One-shot build, optional template merge, quality gate, and compliance report.")
        ap.add_argument("draft", help="Path to draft.json")
        ap.add_argument("--out", required=True, help="New output directory")
        ap.add_argument("--template", help="Optional university .docx template for preserving front/back pages")
        ap.add_argument("--keep-front", action="store_true", help="Preserve cover & declaration front pages from --template")
        ap.add_argument("--keep-back", action="store_true", help="Preserve back review/grading pages from --template")
        ap.add_argument("--front-until", type=int, help="Optional 1-based boundary element count for --keep-front")
        ap.add_argument("--back-from", type=int, help="Optional 1-based start element index for --keep-back")
        ap.add_argument("--preset", help="Optional preset id for compliance comparison")
        ap.add_argument("--draft-only", action="store_true", help="Skip LibreOffice pagination and build draft-only Word")
        ap.add_argument("--overwrite", action="store_true", help="Overwrite existing output directory")
        ap.add_argument("--auto-version", action="store_true", help="Auto-increment output directory name if it already exists")
        ap.add_argument("--report-name", default="compliance-report.md", help="Compliance report Markdown filename (default: compliance-report.md)")
        ap.add_argument("--compact", action="store_true", help="Compact JSON output to minimize AI token usage")
        return run_build_pipeline(ap.parse_args(rest))

    if cmd == "extract":
        py_exe, _ = find_best_python(need_docx=True)
        if not rest:
            print("用法: python scripts/run.py extract <学校模板.docx> [--output extracted_rules.json] [--as-preset-pr --preset-id myuni-thesis --school 校名]")
            return 2
        if "--as-preset-pr" in rest:
            ap = argparse.ArgumentParser(prog="run.py extract --as-preset-pr")
            ap.add_argument("template", type=Path)
            ap.add_argument("--as-preset-pr", action="store_true")
            ap.add_argument("--preset-id", default="myuni-thesis")
            ap.add_argument("--school", default="示例高校")
            ap.add_argument("--paper-type", default="毕业论文")
            ap.add_argument("--spec-url", default="")
            ap.add_argument("--output", type=Path)
            ea = ap.parse_args(rest)
            tr = _exec_script(py_exe, "template.py", [str(ea.template), "--extract-rules"], capture=True)
            if tr.returncode != 0:
                print(tr.stderr or tr.stdout)
                return tr.returncode
            import presets as _presets
            extracted = json.loads(tr.stdout)
            scaffold = _presets.preset_from_extracted(
                extracted, preset_id=ea.preset_id, school=ea.school, paper_type=ea.paper_type, spec_url=ea.spec_url
            )
            txt = json.dumps(scaffold, ensure_ascii=False, indent=2) + "\n"
            if ea.output:
                ea.output.parent.mkdir(parents=True, exist_ok=True)
                ea.output.write_text(txt, encoding="utf-8")
                print(json.dumps({"ok": True, "written": str(ea.output), "preset_id": ea.preset_id}, ensure_ascii=False))
            else:
                print(txt, end="")
            return 0
        return _exec_script(py_exe, "template.py", [rest[0], "--extract-rules", *rest[1:]]).returncode

    if cmd in ("merge-front", "merge-back"):
        if len(rest) < 2:
            print(f"用法: python scripts/run.py {cmd} <学校模板.docx> <正文稿.docx> --output <成品.docx>")
            return 2
        py_exe, _ = find_best_python(need_docx=True)
        return _exec_script(py_exe, "template.py", [rest[0], "--" + cmd, *rest[1:]]).returncode

    if cmd == "selftest":
        py_exe, _ = find_best_python(need_docx=True)
        if "--full" in rest:
            forwarded = [a for a in rest if a != "--full"]
            return _exec_script(py_exe, "selftest.py", forwarded).returncode
        # Default fast unit tier (< 3s) when tests/unit exists; falls back to selftest.py inside slim zip
        unit_dir = SKILL_ROOT / "tests" / "unit"
        if unit_dir.is_dir():
            env = os.environ.copy()
            env["PYTHONUTF8"] = "1"
            env["PYTHONDONTWRITEBYTECODE"] = "1"
            cmd_args = [py_exe, "-B", "-X", "utf8", "-W", "error::ResourceWarning", "-m", "unittest", "discover", "-s", str(unit_dir), "-v"]
            return subprocess.run(cmd_args, env=env, timeout=120).returncode
        return _exec_script(py_exe, "selftest.py", rest).returncode

    if cmd in SCRIPT_MAP:
        script_name, need_docx = SCRIPT_MAP[cmd]
        py_exe, _ = find_best_python(need_docx=need_docx)
        return _exec_script(py_exe, script_name, rest).returncode

    print(f"未知子命令: {cmd}，运行 python scripts/run.py --help 查看帮助")
    return 2


if __name__ == "__main__":
    raise SystemExit(main())

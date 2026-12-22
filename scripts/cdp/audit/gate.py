"""One-shot unified quality gate for any .docx or .md paper.
Combines OOXML validation, generator/evidence audit (when applicable),
bidirectional citation & GB/T 7714 audit, and independent manuscript prose/typography/consistency checks,
returning prioritized next_actions for both strong and lightweight agents."""
import argparse
import json
from pathlib import Path
from zipfile import BadZipFile

from cite import AUDIT_STANDARDS, audit_file as cite_audit
from manuscript import check_manuscript


def run_all(target, draft=None, layout=None, profile=None, style='auto', standard=None, terms=None, genre=None, transcripts=None, preset=None, rules=None, compliance_md=None):
    ext = target.suffix.lower()
    report = dict(
        file=str(target),
        scope=dict(draft=bool(draft), layout=bool(layout), genre=genre,
                   transcript=bool(transcripts), online_lookup=False),
        ooxml_issues=[],
        audit=None,
        compliance=None,
        citations=None,
        manuscript=None,
        blocking_errors=[],
        warnings=[],
        diagnostics=[],
        next_actions=[],
    )

    ctx = None
    if ext == '.docx':
        from cdp.context import DocxContext
        from template import validate_ooxml
        try:
            ctx = DocxContext(target)
            ooxml = validate_ooxml(target, ctx=ctx)
        except (BadZipFile, OSError) as exc:
            ooxml = [f'无法读取 Word 文件，请检查路径与文件完整性（{exc}）']
        if ooxml:
            # Do not pass a broken archive to the remaining readers.
            report.update(
                passed=False,
                ooxml_issues=ooxml,
                blocking_errors=['OOXML: ' + msg for msg in ooxml],
                summary_counts=dict(blocking_errors=len(ooxml), warnings=0, prose=0,
                                    typography=0, consistency=0, exhibits=0, hygiene=0),
                next_actions=['请先修复 Word 文件结构再重查，本次未检查正文与引文。'],
            )
            return report

        draft_data = json.loads(draft.read_text('utf-8-sig')) if draft else None
        if draft_data and standard is None:
            standard = draft_data.get('citation_format')
        layout_data = json.loads(layout.read_text('utf-8-sig')) if layout else None
        # Auto-associate sibling layout.json when document_sha256 matches the target DOCX
        if layout_data is None:
            sibling_layout = target.resolve().parent / 'layout.json'
            if sibling_layout.is_file():
                try:
                    cand_layout = json.loads(sibling_layout.read_text('utf-8-sig'))
                    if isinstance(cand_layout, dict) and cand_layout.get('document_sha256') == ctx.sha256:
                        layout_data = cand_layout
                        layout = sibling_layout
                        report['scope']['layout'] = True
                        report['scope']['layout_auto_matched'] = True
                except Exception:
                    pass
        au = None
        run_generator_audit = bool(draft or profile)
        if not run_generator_audit:
            ident = ctx.core_properties.identifier or ''
            if ident.startswith('course-design-paper:'):
                run_generator_audit = True

        if run_generator_audit:
            from audit import check as run_audit
            au = run_audit(target, draft_data, layout_data, profile, base_dir=draft.resolve().parent if draft else None, ctx=ctx)
            report['audit'] = dict(
                body=au.get('body'),
                evidence=au.get('evidence'),
                errors=au.get('errors', []),
                review=au.get('review', []),
            )
            report['blocking_errors'].extend(au.get('errors', []))
            report['warnings'].extend(au.get('review', []))
            report['diagnostics'].extend(au.get('diagnostics', []))

        if preset or rules or draft or compliance_md:
            from compliance_report import compose_report, render_markdown
            comp = compose_report(target, draft_data, preset, rules, layout_data, au, ooxml, ctx=ctx)
            if compliance_md:
                with compliance_md.open('x', encoding='utf-8') as fp:
                    fp.write(render_markdown(comp))
            report['compliance'] = dict(
                spec_source=comp['spec_source'],
                passed=comp['passed'],
                summary_counts=comp['summary_counts'],
                failed_items=[r for r in comp['items'] if r['status'] == 'FAIL'],
                manual_items=[r for r in comp['items'] if r['status'] == 'MANUAL'],
            )
            for item in report['compliance']['failed_items']:
                if item['id'] != 'audit_gate':
                    report['blocking_errors'].append(f'格式核对({item["item"]}): 实测 {item["actual"]}，应为 {item["expected"]}' + (f'（{item["detail"]}）' if item['detail'] else ''))

    if ext in ('.md', '.txt'):
        import native
        fchk = native._check_markdown_formulas(target)
        report['formulas'] = fchk
        for ferr in fchk['errors']:
            hint = f"（{ferr['fix_hint']}）" if ferr.get('fix_hint') else ''
            msg = f"公式语法错误[{ferr.get('location', '')}]: {ferr['message']}{hint}"
            report['blocking_errors'].append(msg)
            report['diagnostics'].append(dict(code=ferr.get('code', 'FORMULA_SYNTAX'), severity='error', location=ferr.get('location', ''), message=msg, fix_hint=ferr.get('fix_hint', '')))
        for fwarn in fchk['warnings']:
            msg = f"公式过宽[{fwarn.get('location', '')}]: {fwarn['message']}"
            report['warnings'].append(msg)
            report['diagnostics'].append(dict(code=fwarn.get('code', 'FORMULA_TOO_WIDE'), severity='warning', location=fwarn.get('location', ''), message=msg, fix_hint=fwarn.get('fix_hint', '')))

    cit = cite_audit(target, style=style, standard=standard, ctx=ctx)
    report['citations'] = dict(
        style=cit['style'],
        standard=cit['standard'],
        body_citations_count=cit['body_citations_count'],
        references_count=cit['references_count'],
        orphan_citations=cit['orphan_citations'],
        uncited_references=cit['uncited_references'],
        order_violations=cit['order_violations'],
        duplicate_references=cit['duplicate_references'],
        errors=cit['errors'],
        warnings=cit['warnings'],
    )
    report['blocking_errors'].extend(cit['errors'])
    report['warnings'].extend(cit['warnings'])

    ms = check_manuscript(target, terms=terms, ctx=ctx)
    report['manuscript'] = ms
    for item in ms['hygiene_issues']:
        if item['kind'] in ('占位符残留', '残留修订痕迹', '残留批注'):
            report['blocking_errors'].append(f'提交卫生({item["kind"]}): {item["detail"]}')
        else:
            report['warnings'].append(f'提交卫生({item["kind"]}): {item["detail"]}')
    for item in ms['exhibit_issues']:
        report['warnings'].append(f'图表({item["kind"]}): {item["detail"]}')
    for item in ms['typography_issues']:
        report['warnings'].append(f'排版({item["kind"]}): 第{item["paragraph"]}段 {item["detail"]}')
    for item in ms['consistency_flags']:
        report['warnings'].append(f'一致性({item["kind"]}): {json.dumps(item, ensure_ascii=False)}')
    for item in ms['prose_flags']:
        report['warnings'].append(f'表达({item["kind"]}): {item.get("match") or item.get("detail")}')

    if genre:
        from eval_suite import evaluate_text, _read_text
        original = [_read_text(p) for p in transcripts] if transcripts else None
        evaluation = evaluate_text(_read_text(target), genre, original)
        report['reasoning'] = evaluation
        report['blocking_errors'].extend(evaluation['findings']['math_mismatch'])
        for category, items in evaluation['findings'].items():
            if category != 'math_mismatch':
                report['warnings'].extend(items)
        if genre in ('interview', 'qualitative') and not original:
            report['warnings'].append('未提供访谈逐字稿，直接引语尚待核验')

    # Deduplicate while preserving order
    report['blocking_errors'] = list(dict.fromkeys(report['blocking_errors']))
    report['warnings'] = list(dict.fromkeys(report['warnings']))

    # Build prioritized plain-Chinese action list so lightweight agents know exactly what to fix first
    actions = []
    if report['audit'] and report['audit']['errors']:
        toc_uncached = any('无页码缓存' in e for e in report['audit']['errors'])
        if toc_uncached:
            actions.append('目录页码域尚未缓存：有 LibreOffice 时用 preview.py 自动渲染回填；无 LibreOffice 时在 Microsoft Word / WPS 中打开并“更新整个目录”后保存。')
        other_err_cnt = sum(1 for e in report['audit']['errors'] if '无页码缓存' not in e)
        if other_err_cnt:
            actions.append(f'修正生成与证据检查的 {other_err_cnt} 项报错（优先补齐真实证据与缺项，不要伪造字段绕过）。')
    elif any('无 LibreOffice 分页' in w or '尚未经 LibreOffice 缓存' in w for w in report['warnings']):
        actions.append('当前为 Tier 2 无 LibreOffice 分页模式：请在 Microsoft Word / WPS 中打开并“更新整个目录”后逐页核对分页与页脚。')
    if cit['orphan_citations'] or cit['uncited_references'] or cit['order_violations']:
        actions.append('对照 citations 中的孤立引文、未引文献和顺序问题，统一正文编号与参考文献表。')
    if any(i['kind'] == '占位符残留' for i in ms['hygiene_issues']):
        actions.append('清理所有占位符/待填写标记。')
    if ms['summary_counts']['prose'] or ms['summary_counts']['consistency']:
        actions.append('逐条润色空泛套话、过强断言，并统一全文术语大小写与用词变体。')
    if ms['summary_counts']['typography'] or ms['summary_counts']['exhibits']:
        actions.append('修正中英文标点、空行/手工缩进坏味及图表编号与前文引用。')
    if ext == '.docx' and not layout and draft and not any('分页' in action for action in actions):
        actions.append('当前未传 --layout，定稿前请运行 preview.py 或在 Microsoft Word 中更新域并逐页复核分页。')
    if genre and report['reasoning']['total_issues']:
        actions.append('逐条核对文种检查中的数值和推理依据。')
    if report['blocking_errors'] and not actions:
        actions.append('处理 blocking_errors 中的全部错误后重查。')
    if report['warnings']:
        actions.append('复核警告及其适用范围。')
    if not actions:
        actions.append('本轮已执行的检查通过，定稿前核对事实、实测和打印预览。')

    report['next_actions'] = actions
    report['passed'] = not report['blocking_errors']
    report['summary_counts'] = dict(
        blocking_errors=len(report['blocking_errors']),
        warnings=len(report['warnings']),
        **ms['summary_counts'],
    )
    return report


if __name__ == '__main__':
    import sys as _sys
    if hasattr(_sys.stdout, 'reconfigure'):
        try:
            _sys.stdout.reconfigure(encoding='utf-8', errors='replace')
        except Exception:
            pass
    ap = argparse.ArgumentParser(description='Unified one-shot quality gate for academic papers.')
    ap.add_argument('file', type=Path)
    ap.add_argument('--draft', type=Path)
    ap.add_argument('--layout', type=Path)
    ap.add_argument('--profile', choices=['generic', 'teacher'])
    ap.add_argument('--style', choices=['auto', 'numeric', 'author-year'], default='auto')
    ap.add_argument('--standard', choices=AUDIT_STANDARDS)
    ap.add_argument('--genre', choices=['auto','survey','empirical','review','interview','qualitative','engineering'])
    ap.add_argument('--transcript', action='append', type=Path)
    ap.add_argument('--terms', type=Path)
    ap.add_argument('--preset', help='Compare docx formatting against a built-in university rule preset')
    ap.add_argument('--rules', type=Path, help='Compare docx formatting against extracted/custom rules JSON')
    ap.add_argument('--compliance-md', type=Path, help='Write itemized Markdown compliance report to a new file')
    ap.add_argument('--summary', action='store_true', help='Compact output with top errors/warnings and next_actions')
    ap.add_argument('--compact', action='store_true', help='Ultra-compact token-saving output (failures + locatable diagnostics only)')
    a = ap.parse_args()

    if a.transcript and a.genre not in ('auto','interview','qualitative'):
        ap.error('--transcript 需配合 --genre interview、qualitative 或 auto')
    terms_data = json.loads(a.terms.read_text('utf-8-sig')) if a.terms else None
    res = run_all(a.file, a.draft, a.layout, a.profile, a.style, a.standard, terms_data, a.genre, a.transcript, preset=a.preset, rules=a.rules, compliance_md=a.compliance_md)
    if a.compact:
        res = dict(
            passed=res['passed'],
            counts=res['summary_counts'],
            errors=res['blocking_errors'][:12],
            diagnostics=[d for d in res.get('diagnostics', []) if d.get('severity') == 'error'][:10],
            next_actions=res['next_actions'][:5],
        )
    elif a.summary:
        res = dict(
            file=res['file'], scope=res['scope'],
            passed=res['passed'],
            summary_counts=res['summary_counts'],
            compliance_summary=res['compliance']['summary_counts'] if res.get('compliance') else None,
            blocking_errors=res['blocking_errors'][:15],
            warnings=res['warnings'][:15],
            diagnostics=res.get('diagnostics', [])[:15],
            next_actions=res['next_actions'],
        )
    print(json.dumps(res, ensure_ascii=False, indent=None if (a.summary or a.compact) else 2))
    raise SystemExit(0 if res['passed'] else 1)

"""One-shot unified quality gate for any .docx or .md paper.
Combines OOXML validation, generator/evidence audit (when applicable),
bidirectional citation & GB/T 7714 audit, and independent manuscript prose/typography/consistency checks,
returning prioritized next_actions for both strong and lightweight agents."""
import argparse
import json
from pathlib import Path

from cite import audit_file as cite_audit
from manuscript import check_manuscript


def run_all(target, draft=None, layout=None, profile=None, style='auto', standard='gbt2015', terms=None, genre=None, transcripts=None, preset=None, rules=None):
    ext = target.suffix.lower()
    report = dict(
        file=str(target),
        ooxml_issues=[],
        audit=None,
        compliance=None,
        citations=None,
        manuscript=None,
        blocking_errors=[],
        warnings=[],
        next_actions=[],
    )

    if ext == '.docx':
        from template import validate_ooxml
        ooxml = validate_ooxml(target)
        report['ooxml_issues'] = ooxml
        for msg in ooxml:
            report['blocking_errors'].append('OOXML: ' + msg)

        run_generator_audit = bool(draft or profile)
        if not run_generator_audit and not ooxml:
            from docx import Document
            ident = Document(target).core_properties.identifier or ''
            if ident.startswith('course-design-paper:'):
                run_generator_audit = True

        if run_generator_audit:
            from audit import check as run_audit
            read = lambda p: json.loads(p.read_text('utf-8-sig')) if p else None
            au = run_audit(target, read(draft), read(layout), profile, base_dir=draft.resolve().parent if draft else None)
            report['audit'] = dict(
                body=au.get('body'),
                evidence=au.get('evidence'),
                errors=au.get('errors', []),
                review=au.get('review', []),
            )
            report['blocking_errors'].extend(au.get('errors', []))
            report['warnings'].extend(au.get('review', []))

        if not ooxml and (preset or rules or draft):
            from compliance_report import build_compliance_report
            comp = build_compliance_report(target, draft_path=draft, preset_id=preset, rules_path=rules, layout_path=layout)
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

    cit = cite_audit(target, style=style, standard=standard)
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

    ms = check_manuscript(target, terms=terms)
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
    if report['ooxml_issues']:
        actions.append('先修复 OOXML 结构错误，再继续编辑或交付。')
    if report['audit'] and report['audit']['errors']:
        toc_uncached = any('无页码缓存' in e for e in report['audit']['errors'])
        if toc_uncached:
            actions.append('目录页码域尚未缓存：有 LibreOffice 时用 preview.py 自动渲染回填；无 LibreOffice 时在 Microsoft Word / WPS 中打开并“更新整个目录”后保存。')
        other_err_cnt = sum(1 for e in report['audit']['errors'] if '无页码缓存' not in e)
        if other_err_cnt:
            actions.append(f'修正生成与证据检查的 {other_err_cnt} 项报错（优先补齐真实证据与缺项，不要伪造字段绕过）。')
    if cit['orphan_citations'] or cit['uncited_references'] or cit['order_violations']:
        actions.append('对照 citations 中的孤立引文、未引文献和顺序问题，统一正文编号与参考文献表。')
    if any(i['kind'] == '占位符残留' for i in ms['hygiene_issues']):
        actions.append('清理所有占位符/待填写标记。')
    if ms['summary_counts']['prose'] or ms['summary_counts']['consistency']:
        actions.append('逐条润色空泛套话、过强断言，并统一全文术语大小写与用词变体。')
    if ms['summary_counts']['typography'] or ms['summary_counts']['exhibits']:
        actions.append('修正中英文标点、空行/手工缩进坏味及图表编号与前文引用。')
    if ext == '.docx' and not layout and draft:
        actions.append('当前未传 --layout，定稿前请运行 preview.py 或在 Microsoft Word 中更新域并逐页复核分页。')
    if genre and report['reasoning']['total_issues']:
        actions.append('逐条核对文种检查中的数值和推理依据。')
    if report['blocking_errors'] and not actions:
        actions.append('处理 blocking_errors 中的全部错误后重查。')
    if report['warnings']:
        actions.append('复核警告及其适用范围。')
    if not actions:
        actions.append('本轮已执行的检查通过，定稿前核对事实、实测和打印预览。')
    report['scope'] = dict(draft=bool(draft), layout=bool(layout), genre=genre,
                           transcript=bool(transcripts), online_lookup=False)

    report['next_actions'] = actions
    report['passed'] = not report['blocking_errors']
    report['summary_counts'] = dict(
        blocking_errors=len(report['blocking_errors']),
        warnings=len(report['warnings']),
        prose=ms['summary_counts']['prose'],
        typography=ms['summary_counts']['typography'],
        consistency=ms['summary_counts']['consistency'],
        exhibits=ms['summary_counts']['exhibits'],
        hygiene=ms['summary_counts']['hygiene'],
    )
    return report


if __name__ == '__main__':
    import sys as _sys
    if hasattr(_sys.stdout, 'reconfigure'):
        try: _sys.stdout.reconfigure(encoding='utf-8', errors='replace')
        except Exception: pass
    ap = argparse.ArgumentParser(description='Unified one-shot quality gate for academic papers.')
    ap.add_argument('file', type=Path)
    ap.add_argument('--draft', type=Path)
    ap.add_argument('--layout', type=Path)
    ap.add_argument('--profile', choices=['cloud', 'data', 'program', 'image', 'generic'])
    ap.add_argument('--style', choices=['auto', 'numeric', 'author-year'], default='auto')
    ap.add_argument('--standard', choices=['gbt2015', 'gbt2025'], default='gbt2015')
    ap.add_argument('--genre', choices=['auto','survey','empirical','review','interview','qualitative','engineering'])
    ap.add_argument('--transcript', action='append', type=Path)
    ap.add_argument('--terms', type=Path)
    ap.add_argument('--preset', help='Compare docx formatting against a built-in university rule preset')
    ap.add_argument('--rules', type=Path, help='Compare docx formatting against extracted/custom rules JSON')
    ap.add_argument('--compliance-md', type=Path, help='Write itemized Markdown compliance report to a new file')
    ap.add_argument('--summary', action='store_true', help='Compact output with top errors/warnings and next_actions')
    a = ap.parse_args()

    if a.transcript and a.genre not in ('auto','interview','qualitative'):
        ap.error('--transcript 需配合 --genre interview、qualitative 或 auto')
    terms_data = json.loads(a.terms.read_text('utf-8-sig')) if a.terms else None
    res = run_all(a.file, a.draft, a.layout, a.profile, a.style, a.standard, terms_data, a.genre, a.transcript, preset=a.preset, rules=a.rules)
    if a.compliance_md and a.file.suffix.lower() == '.docx':
        from compliance_report import build_compliance_report, render_markdown
        comp = build_compliance_report(a.file, draft_path=a.draft, preset_id=a.preset, rules_path=a.rules, layout_path=a.layout)
        with a.compliance_md.open('x', encoding='utf-8') as fp:
            fp.write(render_markdown(comp))
    if a.summary:
        res = dict(
            file=res['file'], scope=res['scope'],
            passed=res['passed'],
            summary_counts=res['summary_counts'],
            compliance_summary=res['compliance']['summary_counts'] if res.get('compliance') else None,
            blocking_errors=res['blocking_errors'][:15],
            warnings=res['warnings'][:15],
            next_actions=res['next_actions'],
        )
    print(json.dumps(res, ensure_ascii=False, indent=None if a.summary else 2))
    raise SystemExit(0 if res['passed'] else 1)

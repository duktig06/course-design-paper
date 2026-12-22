"""Itemized Requirement-vs-Actual Formatting & Structural Compliance Report.
Compares school/teacher formatting rules (from draft.json, preset, or extracted template rules)
against actual measured properties in any .docx file, outputting structured JSON or Markdown."""
import argparse
import json
import re
from pathlib import Path
from docx.oxml.ns import qn

import presets
import teacher
from template import extract_rules, validate_ooxml


def _attr(el, key):
    return None if el is None else el.get(qn('w:' + key))


def _fmt_style_spec(st):
    parts = [f"{st.get('cn', '宋体')}/{st.get('latin', 'Times New Roman')}"]
    if 'pt' in st:
        parts.append(f"{st['pt']}pt")
    if 'bold' in st:
        parts.append('加粗' if st['bold'] else '不加粗')
    if 'exact' in st:
        parts.append(f"固定{st['exact']}磅")
    elif 'multiple' in st:
        parts.append(f"{st['multiple']}倍行距")
    if st.get('indent'):
        parts.append(f"首行缩进{st['indent']}pt")
    if st.get('align'):
        align_cn = {'left': '左对齐', 'center': '居中', 'right': '右对齐', 'justify': '两端对齐'}
        parts.append(align_cn.get(st['align'], st['align']))
    return '、'.join(parts)


def _compare_style_dict(actual, expected):
    """Compare extracted style dict against expected teacher.style dict. Returns list of mismatch descriptions."""
    mismatches = []
    if not actual:
        return ['未检测到对应段落样本']
    for field, label in (('cn', '中文字体'), ('latin', '西文字体'), ('align', '对齐方式')):
        if expected.get(field) and actual.get(field) and actual[field] != expected[field]:
            mismatches.append(f"{label}={actual[field]}(应为{expected[field]})")
    if expected.get('pt') and actual.get('pt') and abs(actual['pt'] - expected['pt']) > 0.25:
        mismatches.append(f"字号={actual['pt']}pt(应为{expected['pt']}pt)")
    if 'bold' in expected and 'bold' in actual and bool(actual['bold']) != bool(expected['bold']):
        mismatches.append(f"加粗={'是' if actual['bold'] else '否'}(应为{'是' if expected['bold'] else '否'})")
    if 'exact' in expected:
        if 'exact' not in actual or abs(actual['exact'] - expected['exact']) > 0.5:
            got = f"固定{actual['exact']}磅" if 'exact' in actual else (f"{actual['multiple']}倍" if 'multiple' in actual else '未显式设置')
            mismatches.append(f"行距={got}(应为固定{expected['exact']}磅)")
    elif 'multiple' in expected:
        if 'exact' in actual:
            mismatches.append(f"行距=固定{actual['exact']}磅(应为{expected['multiple']}倍)")
        elif 'multiple' in actual and abs(actual['multiple'] - expected['multiple']) > 0.05:
            mismatches.append(f"行距={actual['multiple']}倍(应为{expected['multiple']}倍)")
    if expected.get('indent', 0) > 0:
        if actual.get('indent') is None or abs(actual['indent'] - expected['indent']) > 2.0:
            mismatches.append(f"首行缩进={actual.get('indent', 0)}pt(应为{expected['indent']}pt)")
    return mismatches


def _load_rules_bundle(draft_data, preset_id, rules_path):
    """Use a named preset or the draft as baseline, then apply explicit comparison rules."""
    rules = {}
    spec_meta = {}
    user_assets = []
    source_label = '通用默认规范'

    if preset_id:
        p = presets.get_preset(preset_id)
        rules = teacher.resolve({'profile': 'teacher', 'teacher': {'rules': p['rules'], 'criteria': p['criteria']}})
        spec_meta = dict(preset=p['id'], school=p['school'], paper_type=p['paper_type'], spec_version=p['spec_version'])
        user_assets = list(p.get('user_assets', []))
        source_label = p['name']

    elif draft_data and draft_data.get('profile') == 'teacher':
        rules = teacher.resolve(draft_data)
        sm = draft_data.get('teacher', {}).get('spec_meta') or {}
        if sm:
            spec_meta.update(sm)
            if sm.get('user_assets'):
                user_assets = list(sm['user_assets'])
            if sm.get('school') or sm.get('paper_type'):
                source_label = f"{sm.get('school', '')}{sm.get('cohort', '')}{sm.get('paper_type', '')}".strip() or source_label
    elif draft_data:
        for k in ('toc', 'toc_depth', 'show_total', 'margins'):
            if k in draft_data:
                rules[k] = draft_data[k]

    if rules_path:
        raw_r = json.loads(rules_path.read_text('utf-8-sig'))
        if 'teacher_rule' in raw_r:
            r_list = [raw_r['teacher_rule']]
            source_label = raw_r['teacher_rule'].get('source', rules_path.name)
        elif 'rules' in raw_r:
            r_list = raw_r['rules']
            source_label = rules_path.name
        elif 'set' in raw_r:
            r_list = [raw_r]
            source_label = raw_r.get('source', rules_path.name)
        else:
            r_list = [{'source': rules_path.name, 'set': raw_r}]
            source_label = rules_path.name
        extra = teacher.resolve({'profile': 'teacher', 'teacher': {'rules': r_list, 'criteria': [{'source': source_label, 'item': '规则校验', 'status': 'pending'}]}})
        rules = teacher.merge_rules(rules, extra)

    return rules, spec_meta, user_assets, source_label


def build_compliance_report(docx_path, draft_path=None, preset_id=None, rules_path=None, layout_path=None, *, ctx=None):
    from cdp.context import ensure_context
    docx_path = Path(docx_path)
    context = ensure_context(docx_path, ctx)
    draft_data = json.loads(draft_path.read_text('utf-8-sig')) if draft_path else None
    layout = json.loads(layout_path.read_text('utf-8-sig')) if layout_path else None
    ooxml_issues = validate_ooxml(docx_path, ctx=context)
    audit_res = None
    if draft_data:
        from audit import check
        audit_res = check(docx_path, draft_data, layout, base_dir=draft_path.resolve().parent, ctx=context)
    return compose_report(docx_path, draft_data, preset_id, rules_path, layout, audit_res, ooxml_issues, ctx=context)


def compose_report(docx_path, draft_data, preset_id, rules_path, layout, audit_res, ooxml_issues, *, ctx=None):
    """Use the same input snapshot and checks for JSON and Markdown output."""
    from cdp.context import ensure_context
    rules, spec_meta, user_assets, source_label = _load_rules_bundle(draft_data, preset_id, rules_path)
    context = ensure_context(docx_path, ctx)
    doc = context.document
    extracted = extract_rules(docx_path, ctx=context)
    secs = extracted['sections_summary']
    styles_meta = extracted['extracted_styles']
    styles_actual = {k: v['style'] for k, v in styles_meta.items()}
    rows = []

    def add(item_id, category, item, expected, actual, status, detail=''):
        rows.append(dict(id=item_id, category=category, item=item, expected=str(expected), actual=str(actual), status=status, detail=detail))

    # 1. OOXML integrity
    add('ooxml', '结构卫生', 'OOXML 包完整性', '无结构报错', '通过' if not ooxml_issues else f'{len(ooxml_issues)} 项错误',
        'PASS' if not ooxml_issues else 'FAIL', '; '.join(ooxml_issues[:3]))

    # 2. Page size (A4)
    non_a4 = [f"第{s['index']+1}节({s['page_cm'][0]}×{s['page_cm'][1]}cm)" for s in secs if s['page_cm'] != [21.0, 29.7]]
    add('page_size', '页面设置', '页面大小', 'A4 (21.0×29.7 cm)', '全部 A4' if not non_a4 else ', '.join(non_a4),
        'PASS' if not non_a4 else 'FAIL')

    # 3. Margins
    exp_margins = rules.get('margins', [3, 2.5, 3, 2])
    body_sec = next((s for s in reversed(secs) if s['pg_num_fmt'] == 'decimal' or 'PAGE' in s['footer_fields']), secs[-1] if secs else None)
    act_margins = body_sec['margins_cm'] if body_sec else []
    m_ok = len(act_margins) == 4 and all(v is not None and abs(v - e) <= 0.05 for v, e in zip(act_margins, exp_margins))
    add('margins', '页面设置', '页边距（上/下/左/右）',
        '/'.join(f'{round(x*10, 1)}' for x in exp_margins) + ' mm',
        '/'.join(f'{round(x*10, 1)}' for x in act_margins) + ' mm' if act_margins else '未检测到',
        'PASS' if m_ok else 'FAIL')

    # 4. Body header
    if 'header' in rules:
        hs = teacher.normalize_header(rules['header'])
        act_hdr = body_sec['header_style'] if body_sec else None
        if not act_hdr:
            add('header', '页眉页脚', '正文页眉', f"{hs['text']}（{hs['cn']} {hs['pt']}pt）", '无页眉', 'FAIL', '正文节缺少指定页眉')
        else:
            hdr_errs = []
            if act_hdr['text'] != hs['text']:
                hdr_errs.append(f"文字为“{act_hdr['text']}”")
            if abs(act_hdr['pt'] - hs['pt']) > 0.25:
                hdr_errs.append(f"字号为{act_hdr['pt']}pt")
            if act_hdr['align'] != hs['align']:
                hdr_errs.append(f"对齐为{act_hdr['align']}")
            add('header', '页眉页脚', '正文页眉', f"{hs['text']}（{hs['cn']} {hs['pt']}pt）",
                f"{act_hdr['text']}（{act_hdr['cn']} {act_hdr['pt']}pt）",
                'PASS' if not hdr_errs else 'FAIL', '; '.join(hdr_errs))
    else:
        add('header', '页眉页脚', '正文页眉', '无强制要求', body_sec['header_text'] or '无' if body_sec else '无', 'N/A')

    # 5. Body page numbering
    show_total = rules.get('show_total', False)
    if body_sec:
        has_page = 'PAGE' in body_sec['footer_fields']
        has_secpages = 'SECTIONPAGES' in body_sec['footer_fields']
        has_numpages = 'NUMPAGES' in body_sec['footer_fields']
        starts_1 = body_sec['pg_num_start'] == '1' and body_sec['pg_num_fmt'] in ('decimal', None)
        pnum_errs = []
        if not starts_1:
            pnum_errs.append('未从阿拉伯数字1开始编号')
        if not has_page:
            pnum_errs.append('缺少 PAGE 域')
        if has_numpages:
            pnum_errs.append('误用 NUMPAGES（整篇总页数）')
        if show_total and not has_secpages:
            pnum_errs.append('缺少 SECTIONPAGES（本节总页数）')
        exp_desc = '从1编号，含“第X页 共X页”(SECTIONPAGES)' if show_total else '从1编号，阿拉伯数字(PAGE)'
        act_desc = f"起始={body_sec['pg_num_start']}, 域={body_sec['footer_fields'] or '无'}"
        add('body_page_num', '页眉页脚', '正文页码', exp_desc, act_desc, 'PASS' if not pnum_errs else 'FAIL', '; '.join(pnum_errs))

    # 6. Separate abstract & Roman numbering
    abs_layout = rules.get('abstract_layout', 'inline')
    roman_secs = [s for s in secs if s['pg_num_fmt'] in ('upperRoman', 'lowerRoman')]
    if abs_layout == 'separate':
        abs_pnum = rules.get('abstract_page_num', 'roman')
        compact_ps = [re.sub(r'\s+', '', p.text) for p in doc.paragraphs]
        has_cn_abs = any(t in ('摘要', '内容摘要') for t in compact_ps)
        has_en_abs = any(t.lower() == 'abstract' for t in compact_ps)
        en_break = any(p.paragraph_format.page_break_before for p in doc.paragraphs if re.sub(r'\s+', '', p.text).lower() == 'abstract')
        abs_errs = []
        if not has_cn_abs:
            abs_errs.append('缺少中文摘要')
        if has_en_abs and not en_break:
            abs_errs.append('英文摘要未独立分页(page_break_before)')
        if abs_pnum in ('roman', 'lower_roman') and not any(s['pg_num_start'] == '1' for s in roman_secs):
            abs_errs.append('缺少从 I/i 开始的罗马数字摘要节')
        add('abstract_section', '前置与分节', '中英文摘要独立成页与罗马页码',
            '中英文各独立成页，罗马数字连续编号',
            f"中文摘要={'有' if has_cn_abs else '无'}，英文分页={'是' if en_break else '否'}，罗马节数={len(roman_secs)}",
            'PASS' if not abs_errs else 'FAIL', '; '.join(abs_errs))

    # 7. TOC section & page numbering
    want_toc = rules.get('toc', True)
    toc_pnum = rules.get('toc_page_num', 'none')
    if want_toc:
        has_toc_field = any('TOC' in ' '.join(p._p.xpath('.//w:instrText/text()')) for p in doc.paragraphs)
        toc_entries = [p for p in doc.paragraphs if re.fullmatch(r'toc[123]', re.sub(r'\s+', '', p.style.name).lower())]
        toc_errs = []
        if not has_toc_field:
            toc_errs.append('缺少原生 Word TOC 域')
        if not toc_entries:
            toc_errs.append('缺少目录条目')
        if toc_pnum in ('roman_restart', 'lower_roman_restart'):
            restart_roman = [s for s in roman_secs if s['pg_num_start'] == '1']
            need_cnt = 2 if (abs_layout == 'separate' and rules.get('abstract_page_num', 'roman') in ('roman', 'lower_roman')) else 1
            if len(restart_roman) < need_cnt:
                toc_errs.append('目录未配置从 I/i 重新编号的罗马数字页码')
        add('toc_structure', '目录与导航', '自动目录与页码编号',
            f"原生三级目录，页码={toc_pnum}",
            f"TOC域={'有' if has_toc_field else '无'}，条目={len(toc_entries)}，罗马节={len(roman_secs)}",
            'PASS' if not toc_errs else 'FAIL', '; '.join(toc_errs))

    # 8. Detailed style role comparisons
    style_checks = [
        ('body', '正文样式', '正文格式'),
        ('title', '正文样式', '论文题名'),
        ('h1', '标题样式', '一级标题'),
        ('h2', '标题样式', '二级标题'),
        ('h3', '标题样式', '三级标题'),
        ('toc_title', '目录与导航', '目录标题'),
        ('toc_l1', '目录与导航', '一级目录条目'),
        ('toc_l2', '目录与导航', '二级目录条目'),
        ('toc_l3', '目录与导航', '三级目录条目'),
        ('caption', '图表与公式', '图表题注'),
        ('table_header', '图表与公式', '表格表头字体'),
        ('table_cell', '图表与公式', '表格正文内容'),
        ('table_note', '图表与公式', '表格下方注释'),
        ('reference', '篇幅与引文', '参考文献条目格式'),
    ]
    for role, cat, label in style_checks:
        if not want_toc and role.startswith('toc'):
            continue
        if role not in rules and role not in ('body', 'h1', 'h2'):
            continue
        exp_st = teacher.style(rules, role)
        act_st = styles_actual.get(role)
        prov = (styles_meta.get(role) or {}).get('provenance', '')
        if not act_st or prov == 'style_definition':
            if role in ('h2', 'h3', 'toc_l2', 'toc_l3', 'table_note', 'table_header', 'table_cell', 'caption', 'title', 'reference'):
                add(f'style_{role}', cat, label, _fmt_style_spec(exp_st), '文中未出现该元素', 'N/A')
                continue
        cmp_exp = exp_st
        # When draft tables specify custom per-column body align, table_cell alignment is per-column rather than uniform
        if role == 'table_cell' and draft_data:
            tbl_blocks = [b for b in (draft_data.get('blocks', []) + draft_data.get('appendix', [])) if isinstance(b, dict) and 'table' in b]
            if tbl_blocks and tbl_blocks[0].get('align'):
                cmp_exp = dict(exp_st, align=tbl_blocks[0]['align'][0])
        mismatches = _compare_style_dict(act_st, cmp_exp)
        add(f'style_{role}', cat, label, _fmt_style_spec(exp_st),
            _fmt_style_spec(act_st) if act_st else '未检测到',
            'PASS' if not mismatches else 'FAIL', '; '.join(mismatches))

    # 9. Three-line table check
    exp_tbl = rules.get('table_style', 'three')
    act_tbl = extracted['teacher_rule']['set'].get('table_style')
    if act_tbl:
        add('table_style', '图表与公式', '表格边框样式', exp_tbl, act_tbl, 'PASS' if act_tbl == exp_tbl else 'FAIL')
    else:
        add('table_style', '图表与公式', '表格边框样式', exp_tbl, '正文无数据表', 'N/A')

    # 10. Appendix independent numbering
    app_mode = rules.get('appendix_numbering', 'continuous')
    if app_mode != 'continuous':
        cmds = ' '.join(doc._element.xpath('.//w:instrText/text()'))
        has_app_seq = bool(re.search(r'SEQ\s+Appendix(?:Figure|Table|Equation)', cmds))
        has_app_blocks = bool(draft_data and any(isinstance(b, dict) and set(b) & {'figure', 'table', 'equation', 'math', 'latex'} for b in draft_data.get('appendix', [])))
        if has_app_blocks:
            add('appendix_num', '图表与公式', '附录图表公式独立编号', f'独立编号({app_mode})',
                '已使用独立 Appendix SEQ 域' if has_app_seq else '未检测到独立 SEQ 域',
                'PASS' if has_app_seq else 'FAIL')
        else:
            add('appendix_num', '图表与公式', '附录图表公式独立编号', f'独立编号({app_mode})', '当前无附录图表公式', 'N/A')

    # 11. Footnotes format
    if rules.get('footnote_fmt') == 'circled':
        fn_pr = doc.settings.element.find(qn('w:footnotePr'))
        fn_fmt = _attr(fn_pr.find(qn('w:numFmt')), 'val') if fn_pr is not None else None
        fn_cnt = len(doc._element.xpath('.//w:footnoteReference'))
        if fn_cnt > 0:
            ok_fn = fn_fmt == 'decimalEnclosedCircle'
            add('footnote_fmt', '图表与公式', '脚注圈码格式', '按页圈码(decimalEnclosedCircle)',
                f'{fn_cnt} 条脚注，格式={fn_fmt}', 'PASS' if ok_fn else 'FAIL')
        else:
            add('footnote_fmt', '图表与公式', '脚注圈码格式', '按页圈码', '正文暂无脚注', 'N/A')

    # 12. Audit integration (when draft is provided)
    if draft_data:
        body_u = (audit_res.get('body') or {}).get('units', 0)
        if 'words' in rules:
            lo, hi = rules['words']
            ok_w = (lo is None or body_u >= lo) and (hi is None or body_u <= hi)
            exp_w = f'≥{lo}字' if hi is None else (f'≤{hi}字' if lo is None else f'{lo}～{hi}字')
            add('body_words', '篇幅与引文', '有效正文字数', exp_w, f'{body_u}字', 'PASS' if ok_w else 'FAIL')
        if 'references' in rules:
            lo, hi = rules['references']
            rc = len(draft_data.get('references', []))
            ok_r = (lo is None or rc >= lo) and (hi is None or rc <= hi)
            exp_r = f'≥{lo}条' if hi is None else f'{lo}～{hi}条'
            add('ref_count', '篇幅与引文', '参考文献数量', exp_r, f'{rc}条', 'PASS' if ok_r else 'FAIL')
        add('audit_gate', '综合核验', '生成与证据一致性审计', '0 项阻断错误',
            f"{len(audit_res['errors'])} 项报错，{len(audit_res['review'])} 项复核",
            'PASS' if not audit_res['errors'] else 'FAIL',
            '; '.join(audit_res['errors'][:5]))

    # 13. Pagination / layout verification
    if layout:
        add('layout_render', '分页渲染', 'LibreOffice 分页与目录页码核验', '目录页码与实测一致',
            f"物理页 {layout.get('physical_pages')} 页，正文 {layout.get('body_pages')} 页，罗马页 {len(layout.get('roman', {}))} 页",
            'PASS' if not layout.get('table_errors') else 'FAIL',
            '; '.join(layout.get('table_errors', [])))
        af_actions = layout.get('auto_fit_actions') or []
        if af_actions:
            add('auto_fit', '分页渲染', '有界版面自愈 (Auto-Fit)', '在 ±12% 与不改文边界内优化留白',
                f'已执行 {len(af_actions)} 项自愈调整', 'PASS',
                '; '.join(a.get('detail', '') for a in af_actions[:4]))
        vis_anoms = layout.get('visual_anomalies') or []
        if vis_anoms:
            anom_pages = sorted({a.get('page') for a in vis_anoms if a.get('page')})
            add('visual_anomalies', '分页渲染', '视觉瑕疵巡检 (Contact Sheet)', '无严重版面瑕疵',
                f'检出 {len(vis_anoms)} 项提示（物理页 {anom_pages}）', 'MANUAL',
                '; '.join(a.get('message', '') for a in vis_anoms[:3]))
    else:
        add('layout_render', '分页渲染', '实际分页与目录页码回填', '需 LibreOffice 渲染或 Word 更新域',
            '未提供 layout.json（离线静态检查）', 'MANUAL',
            '请在 Microsoft Word / WPS 中“更新整个目录”并逐页预览核查')

    # 14. Manual verification items (school assets & print check)
    for idx_u, asset in enumerate(user_assets, 1):
        add(f'user_asset_{idx_u}', '用户自备素材', f'自备原件核查 {idx_u}', asset, '公开版不内置学校原件', 'MANUAL',
            '请确认已在副本中保留/替换为学校本届原件并由本人处理签署栏')
    for idx_m, note in enumerate(extracted.get('manual_verify', []), 1):
        add(f'tpl_note_{idx_m}', '模板专项复核', f'模板复核提示 {idx_m}', '人工复核', '检测到特殊对象', 'MANUAL', note)

    counts = {
        'PASS': sum(1 for r in rows if r['status'] == 'PASS'),
        'FAIL': sum(1 for r in rows if r['status'] == 'FAIL'),
        'MANUAL': sum(1 for r in rows if r['status'] == 'MANUAL'),
        'N/A': sum(1 for r in rows if r['status'] == 'N/A'),
    }
    return dict(
        file=str(docx_path),
        spec_source=source_label,
        spec_meta=spec_meta,
        paginated=bool(layout),
        passed=counts['FAIL'] == 0,
        summary_counts=counts,
        items=rows,
    )


def render_markdown(report):
    c = report['summary_counts']
    icon = {'PASS': '✅ 通过', 'FAIL': '❌ 未通过', 'MANUAL': '⚠️ 待人工核查', 'N/A': '➖ 不适用'}
    lines = [
        "# 格式要求与实测结果验收报告",
        "",
    ]
    if not report.get('paginated', True):
        lines.extend([
            "> **⚠️ 未分页验证警示（Tier 2 模式）**：本次构建未执行 LibreOffice 分页渲染，**未做分页与三线表矢量验真**（目录真实页码、跨页断表、页尾孤行与矢量表格边框均未实测验证）。请务必在 Microsoft Word / WPS 中打开文档，右键目录选择「更新整个目录」后逐页人工核查。",
            "",
        ])
    lines.extend([
        f"- **待检文件**：`{report['file']}`",
        f"- **对照规范**：{report['spec_source']}",
        f"- **汇总统计**：✅ 通过 {c['PASS']} 项 ｜ ❌ 未通过 {c['FAIL']} 项 ｜ ⚠️ 待人工核查 {c['MANUAL']} 项 ｜ ➖ 不适用 {c['N/A']} 项",
        "",
        "| 类别 | 检查项目 | 规范要求 | 实测结果 | 状态 | 说明/修正建议 |",
        "| --- | --- | --- | --- | --- | --- |",
    ])
    for r in report['items']:
        def esc(s):
            return str(s).replace('|', '\\|').replace('\n', ' ')
        lines.append(f"| {esc(r['category'])} | {esc(r['item'])} | {esc(r['expected'])} | {esc(r['actual'])} | {icon[r['status']]} | {esc(r['detail'])} |")
    return '\n'.join(lines) + '\n'


if __name__ == '__main__':
    import sys as _sys
    if hasattr(_sys.stdout, 'reconfigure'):
        try:
            _sys.stdout.reconfigure(encoding='utf-8', errors='replace')
        except Exception:
            pass
    ap = argparse.ArgumentParser(description='Generate itemized Requirement-vs-Actual formatting compliance report.')
    ap.add_argument('docx', type=Path)
    ap.add_argument('--draft', type=Path, help='Draft JSON containing teacher.rules & evidence')
    ap.add_argument('--preset', choices=sorted(presets.PRESETS), help='Compare directly against a built-in university rule preset')
    ap.add_argument('--rules', type=Path, help='Rules JSON (e.g. from template.py --extract-rules)')
    ap.add_argument('--layout', type=Path, help='layout.json from preview.py')
    ap.add_argument('--format', choices=['json', 'md'], default='json')
    ap.add_argument('--output', type=Path, help='Write report to a new file')
    args = ap.parse_args()

    rep = build_compliance_report(args.docx, args.draft, args.preset, args.rules, args.layout)
    out_text = render_markdown(rep) if args.format == 'md' else json.dumps(rep, ensure_ascii=False, indent=2) + '\n'
    if args.output:
        with args.output.open('x', encoding='utf-8') as fp:
            fp.write(out_text)
        print(json.dumps(dict(written=str(args.output), passed=rep['passed'], summary_counts=rep['summary_counts']), ensure_ascii=False))
    else:
        print(out_text, end='')
    raise SystemExit(0 if rep['passed'] else 1)

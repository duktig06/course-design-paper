"""Scaffold schema-valid draft JSON, convert Markdown drafts to structured JSON,
or generate template edit-plan JSON using pure Python stdlib."""
import argparse
import hashlib
import json
from pathlib import Path
import re

CHAPTER_PRESETS = {
    'generic': ['背景与目标', '需求与问题分析', '总体设计', '详细实现与分析', '验证与讨论', '总结'],
}

WRITING_OUTLINES = {
    '开题': ['研究问题与范围', '已有研究与不足', '研究方法与材料', '可行性与进度安排'],
    '综述': ['问题与范围', '资料来源与筛选方法', '研究证据与分歧', '研究局限与展望'],
    '实验报告': ['实验目的', '实验条件与方法', '原始记录与结果', '误差分析与讨论', '结论'],
    '问卷': ['研究问题', '抽样与问卷设计', '数据处理与结果', '讨论与局限', '结论'],
    '实证': ['研究问题', '理论依据', '数据与方法', '实证结果', '讨论与局限', '结论'],
    '访谈': ['研究问题', '访谈对象与方法', '主题与证据', '反例与讨论', '结论'],
    '案例': ['问题与选例依据', '材料与分析方法', '案例分析', '讨论与适用范围'],
    '建模': ['问题与假设', '符号与模型', '求解过程', '检验与敏感性分析', '结论与局限'],
    '论文': ['研究问题与背景', '已有研究', '材料与方法', '分析与讨论', '结论'],
}

SCHEMA_GUIDE = dict(
    draft_required=['profile', 'stage', 'title', 'blocks', 'claims'],
    profiles=['generic', 'teacher'],
    stages=['plan', 'draft', 'complete'],
    citation_styles=['numeric', 'author-year'],
    claim_basis=['run', 'source', 'literature', 'provided', 'derivation'],
    blocks_examples=[
        {'h': '1　章节标题', 'level': 1},
        '正文段落，支持 [1]、{fig:1}、{tab:1}、{eq:1}、{fn:1}、{sup:2}、{sub:i}、{it:p}、{math:\\alpha+\\beta_i}。',
        {'list': ['要点一。', '要点二。'], 'ordered': True},
        {'figure': '图题', 'file': 'shots/demo.png', 'width': 13, 'lead': '如{ref}所示。', 'analysis': '结合画面解释结果与局限。'},
        {'table': '表题', 'lead': '结果见{ref}。', 'widths': [2, 3, 3], 'align': ['left', 'right', 'right'], 'rows': [['指标', '基线', '实测'], ['耗时/ms', '120', '85']], 'analysis': '解释各列差异与边界。'},
        {'latex': '\\hat{y} = \\frac{1}{n}\\sum_{i=1}^{n} x_i'},
        {'math': ['y', '=', {'f': ['a', {'sSup': ['b', '2']}]}]},
        {'code': 'print(1)', 'caption': '代码1 示例'},
        {'page': True},
    ],
    plan_modes=['replace', 'track', 'comment', 'clean'],
    markdown_import='--from-md paper.md [--profile generic] [--type 文献综述]',
)


def build_draft(profile='generic', title='【待替换：论文或课设题目】', doc_type=None):
    if profile not in ('generic', 'teacher'):
        raise ValueError('不支持的 profile: ' + str(profile))

    data = dict(
        profile=profile,
        stage='draft',
        title=title,
        meta=dict(course='', school='', college='', name='', id='', major='', **{'class': ''}, teacher='', rank='', date=''),
        blocks=[],
        claims=[dict(text='【待替换：逐字取自正文段落的关键论点】', basis='provided', evidence='【待替换：材料出处或实测记录位置】')],
        references=[],
        sources=[],
    )
    if profile in ('generic', 'teacher') and doc_type:
        data['document_type'] = doc_type
    if profile in CHAPTER_PRESETS:
        outline = CHAPTER_PRESETS[profile]
        if profile == 'generic' and doc_type:
            outline = next((v for k, v in WRITING_OUTLINES.items() if k in doc_type), outline)
        for i, heading in enumerate(outline, 1):
            data['blocks'].append({'h': f'{i}　{heading}'})
            data['blocks'].append(f'【待替换：围绕“{heading}”基于真实材料与证据撰写正文。】')
    else:
        data['blocks'] = [
            {'h': '1　问题与背景'},
            '【待替换：基于本次任务书与真实材料撰写正文。】',
            {'h': '2　方法与分析'},
            '【待替换：交代方法、数据或实现细节。】',
        ]
    if profile == 'teacher':
        data['teacher'] = dict(
            rules=[dict(source='【待替换：任务书或通知出处】', set=dict(cover=True, toc=True))],
            criteria=[dict(source='【待替换：评分表第1行】', item='【待替换：评分项名称】', status='pending')],
            decisions=[],
            unresolved=[],
        )
    return data


def _convert_inline_md(text, fn_map):
    """Convert Markdown inline footnotes [^id] and inline $math$ into draft rich tokens."""
    def _fn_repl(m):
        key = m.group(1)
        if key in fn_map:
            return f'{{fn:{fn_map[key]}}}'
        return m.group(0)
    text = re.sub(r'\[\^([^\]]+)\]', _fn_repl, text)
    # Convert non-currency inline $...$ to {math:...} (Pandoc rule: no inner leading/trailing space, no bare CJK/currency)
    def _math_repl(m):
        expr = m.group(1)
        if not expr or re.fullmatch(r'[\d,]+(?:\.\d+)?', expr):
            return m.group(0)
        if re.search(r'[\u4e00-\u9fff]', expr) and '\\text' not in expr:
            return m.group(0)
        return f'{{math:{expr}}}'
    text = re.sub(r'(?<!\\)\$(?!\$)(?!\s)([^$\n]+?)(?<!\s)(?<!\\)\$', _math_repl, text)
    return text


def _extract_ref_title(ref_text):
    cleaned = re.sub(r'^\[\d+\]\s*', '', ref_text.strip())
    m = re.search(r'[.。]\s*([^.。\[]+?)\s*\[[A-Za-z]+(?:/[A-Za-z]+)?\]', cleaned)
    if m:
        return m.group(1).strip()
    parts = re.split(r'[.。]', cleaned)
    return parts[1].strip() if len(parts) > 1 else cleaned[:60]


def _parse_frontmatter(lines):
    """Parse optional leading YAML-like frontmatter (--- ... ---) using stdlib only."""
    if len(lines) < 3 or lines[0].strip() != '---':
        return {}, lines
    end_idx = None
    for idx in range(1, len(lines)):
        if lines[idx].strip() == '---':
            end_idx = idx
            break
    if end_idx is None:
        return {}, lines
    fm = {}
    for raw_ln in lines[1:end_idx]:
        ln = raw_ln.strip()
        if not ln or ln.startswith('#') or ':' not in ln:
            continue
        k, v = ln.split(':', 1)
        k = k.strip()
        v = v.strip()
        if (v.startswith('"') and v.endswith('"')) or (v.startswith("'") and v.endswith("'")):
            v = v[1:-1]
        elif v.lower() in ('true', 'false'):
            v = v.lower() == 'true'
        fm[k] = v
    return fm, lines[end_idx + 1:]


def _parse_figure_attrs(attr_str):
    """Parse Pandoc/Quarto-style figure attributes: {width=12 note="..." lead="..." analysis="..." label="..."}."""
    attrs = {}
    if not attr_str:
        return attrs
    for m in re.finditer(r'([A-Za-z_][A-Za-z0-9_-]*)\s*=\s*(?:"([^"]*)"|\'([^\']*)\'|([^\s}]+))', attr_str):
        val = m.group(2) if m.group(2) is not None else (m.group(3) if m.group(3) is not None else m.group(4))
        attrs[m.group(1)] = val
    return attrs


def from_markdown(md_path, profile='generic', title=None, doc_type=None):
    """Convert a Markdown manuscript (with optional YAML frontmatter, figure attrs, sibling evidence/bib) into draft JSON."""
    md_file = Path(md_path).resolve()
    raw = md_file.read_text('utf-8-sig')
    frontmatter, lines = _parse_frontmatter(raw.splitlines())
    if frontmatter.get('profile') in ('generic', 'teacher') and profile == 'generic':
        profile = frontmatter['profile']
    if not title and isinstance(frontmatter.get('title'), str) and frontmatter['title'].strip():
        title = frontmatter['title'].strip()
    if not doc_type and isinstance(frontmatter.get('document_type'), str) and frontmatter['document_type'].strip():
        doc_type = frontmatter['document_type'].strip()

    # Preserve original line numbers and exclude literal blocks from structural scans.
    body_lines = lines.copy()
    fn_defs, literals, headings = {}, {}, []
    i = 0
    while i < len(lines):
        start = i
        value = lines[i].strip()
        i += 1
        fence = re.match(r'^(`{3,}|~{3,})', value)
        if fence:
            marker = fence.group(1)
            while i < len(lines):
                end = lines[i].strip()
                if len(end) >= len(marker) and not end.strip(marker[0]):
                    break
                i += 1
            if i == len(lines):
                raise ValueError(f'第 {start+1} 行的代码块未闭合')
            literals[start] = (i+1, {'code': '\n'.join(lines[start+1:i])})
            i += 1
        elif value.startswith('$$'):
            parts = [value[2:]]
            while not parts[-1].rstrip().endswith('$$'):
                if i == len(lines):
                    raise ValueError(f'第 {start+1} 行的公式未闭合')
                parts.append(lines[i])
                i += 1
            tex = '\n'.join(parts).rstrip()[:-2].strip()
            if not tex:
                raise ValueError(f'第 {start+1} 行的公式为空')
            literals[start] = (i, {'latex': tex})
        elif fm := re.match(r'^\[\^([^\]]+)\]:\s*(.+)$', value):
            key = fm.group(1)
            if key in fn_defs:
                raise ValueError(f'第 {start+1} 行的脚注 {key} 重复定义')
            fn_defs[key] = fm.group(2).strip()
            body_lines[start] = ''
        elif re.match(r'^#{1,4}\s+\S', value):
            headings.append(value)
    fn_order = list(fn_defs.keys())
    fn_map = {k: idx for idx, k in enumerate(fn_order, 1)}
    footnotes = [fn_defs[k] for k in fn_order]

    # Determine heading shift if document starts with a single top-level # Title or uses frontmatter title with ## chapters
    h1_count = sum(1 for ln in headings if re.match(r'^#\s+\S', ln))
    h2_count = sum(1 for ln in headings if re.match(r'^##\s+\S', ln))
    shift = 1 if ((h1_count == 1 and h2_count >= 1 and re.match(r'^#\s+', headings[0])) or (h1_count == 0 and h2_count >= 1 and bool(frontmatter.get('title')))) else 0
    detected_title = None

    data = build_draft(profile, title or '【待替换：论文或课设题目】', doc_type)
    data['blocks'] = []
    data['references'] = []
    data['sources'] = []
    if footnotes:
        data['footnotes'] = footnotes

    section = 'body'  # body | abstract | abstract_en | refs | appendix | thanks
    abs_paras, abs_en_paras, thanks_paras = [], [], []
    appendix_blocks = []
    pending_table_cap = None

    def target_blocks():
        return appendix_blocks if section == 'appendix' else data['blocks']

    i = 0
    n = len(body_lines)
    while i < n:
        line = body_lines[i]
        s = line.strip()
        if not s:
            i += 1
            continue

        if i in literals:
            i, block = literals[i]
            target_blocks().append(block)
            continue

        # Headings
        hm = re.match(r'^(#{1,4})\s+(.+)$', s)
        if hm:
            hashes, htext = len(hm.group(1)), hm.group(2).strip()
            if shift == 1 and hashes == 1 and detected_title is None:
                detected_title = htext
                i += 1
                continue
            level = max(1, min(3, hashes - shift))
            compact_h = re.sub(r'\s+', '', htext)
            if compact_h in ('摘要', '内容摘要'):
                section = 'abstract'
            elif compact_h.lower() == 'abstract':
                section = 'abstract_en'
            elif re.fullmatch(r'(?:第?[0-9一二三四五六七八九十]+[章.、．\s　]*)?(?:参考文献|references?)', htext, re.I):
                section = 'refs'
                if htext not in ('参考文献', 'References', 'REFERENCES'):
                    data['reference_title'] = htext
            elif re.fullmatch(r'(?:第?[0-9一二三四五六七八九十]+[章.、．\s　]*)?(?:致\s*谢|acknowledg(?:e)?ments?)', htext, re.I):
                section = 'thanks'
            elif re.match(r'^(?:附录|appendix)', compact_h, re.I):
                section = 'appendix'
                appendix_blocks.append({'h': htext, 'level': level})
            else:
                if section in ('abstract', 'abstract_en'):
                    section = 'body'
                target_blocks().append({'h': htext, 'level': level} if level > 1 else {'h': htext})
            i += 1
            continue

        # Special sections: abstract / abstract_en / refs / thanks
        if section == 'abstract':
            kw_m = re.match(r'^(?:关键词|关键字)[：:]\s*(.+)$', s)
            if kw_m:
                data['keywords'] = [x.strip() for x in re.split(r'[；;，,、]', kw_m.group(1)) if x.strip()]
            else:
                abs_paras.append(_convert_inline_md(s, fn_map))
            i += 1
            continue
        if section == 'abstract_en':
            kw_m = re.match(r'^Key\s*words[：:]\s*(.+)$', s, re.I)
            if kw_m:
                data['keywords_en'] = [x.strip() for x in re.split(r'[;；,，]', kw_m.group(1)) if x.strip()]
            else:
                abs_en_paras.append(_convert_inline_md(s, fn_map))
            i += 1
            continue
        if section == 'refs':
            ref_clean = re.sub(r'^\[\d+\]\s*|^\d+\.\s*', '', s).strip()
            if ref_clean:
                data['references'].append(ref_clean)
                data['sources'].append(dict(
                    title=_extract_ref_title(ref_clean),
                    local='',
                    locator='',
                    claim='',
                    checked='pending',
                ))
            i += 1
            continue
        if section == 'thanks':
            thanks_paras.append(_convert_inline_md(s, fn_map))
            i += 1
            continue

        # Markdown image -> figure block (supports optional {width=12 note="..." lead="..." analysis="..." label="..."})
        img_m = re.fullmatch(r'!\[([^\]]*)\]\(([^)]+)\)(?:\s*\{(.+)\})?', s)
        if img_m:
            cap = img_m.group(1).strip() or '【待替换：图题】'
            fpath = img_m.group(2).strip()
            attrs = _parse_figure_attrs(img_m.group(3) or '')
            fig_block = {
                'figure': cap,
                'file': fpath,
                'width': float(attrs['width']) if attrs.get('width') and re.fullmatch(r'\d+(?:\.\d+)?', attrs['width']) else 13,
                'lead': attrs.get('lead') or '【待替换：说明引入背景，如{ref}所示。】',
                'analysis': attrs.get('analysis') or '【待替换：结合{ref}说明实测结果与局限。】',
            }
            if attrs.get('note'):
                fig_block['note'] = attrs['note']
            if attrs.get('label'):
                fig_block['label'] = attrs['label']
            target_blocks().append(fig_block)
            i += 1
            continue

        # Table caption hint line directly above a Markdown table
        cap_m = re.match(r'^表\s*\d+[\s　:：]+(.+)$', s)
        if cap_m and i + 1 < n and body_lines[i + 1].strip().startswith('|'):
            pending_table_cap = cap_m.group(1).strip()
            i += 1
            continue

        # Markdown GFM table
        if s.startswith('|') and i + 1 < n and re.match(r'^\|?[\s:|-]+\|[\s:|-]*$', body_lines[i + 1].strip()):
            def _split_row(rline):
                row = rline.strip().removeprefix('|')
                cells = ['']
                escaped = False
                for ch in row:
                    if ch == '|' and not escaped:
                        cells.append('')
                    elif escaped and ch in ('|', '\\'):
                        cells[-1] = cells[-1][:-1] + ch
                    else:
                        cells[-1] += ch
                    escaped = ch == '\\' and not escaped
                if len(cells) > 1 and not cells[-1]:
                    cells.pop()
                return [_convert_inline_md(c.strip(), fn_map) for c in cells]
            header = _split_row(s)
            sep_cells = _split_row(body_lines[i + 1])
            if len(sep_cells) != len(header) or not all(re.fullmatch(r':?-+:?', c) for c in sep_cells):
                raise ValueError(f'第 {i+2} 行的表格分隔符或列数不符')
            aligns = []
            for sc in sep_cells[:len(header)]:
                if sc.startswith(':') and sc.endswith(':'):
                    aligns.append('center')
                elif sc.endswith(':'):
                    aligns.append('right')
                else:
                    aligns.append('left')
            rows = [header]
            i += 2
            while i < n and body_lines[i].strip().startswith('|'):
                r = _split_row(body_lines[i])
                if len(r) != len(header):
                    raise ValueError(f'第 {i+1} 行的表格应有 {len(header)} 列，实际 {len(r)} 列')
                rows.append(r)
                i += 1
            if len(rows) == 1:
                raise ValueError(f'第 {i-1} 行的表格缺少数据行')
            tbl_block = {
                'table': pending_table_cap or '【待替换：表题】',
                'lead': '【待替换：说明引入背景，结果见{ref}。】',
                'widths': [2] * len(header),
                'rows': rows,
                'analysis': '【待替换：结合{ref}各列数据解释差异与边界。】',
            }
            if any(a != 'left' for a in aligns) and len(aligns) == len(header):
                tbl_block['align'] = aligns
            pending_table_cap = None
            target_blocks().append(tbl_block)
            continue

        # Lists (ordered or unordered)
        ul_m = re.match(r'^[-*+]\s+(.+)$', s)
        ol_m = re.match(r'^\d+[.)]\s+(.+)$', s)
        if ul_m or ol_m:
            ordered = bool(ol_m)
            items = []
            while i < n:
                cur_s = body_lines[i].strip()
                m_item = re.match(r'^\d+[.)]\s+(.+)$', cur_s) if ordered else re.match(r'^[-*+]\s+(.+)$', cur_s)
                if not m_item:
                    break
                items.append(_convert_inline_md(m_item.group(1).strip(), fn_map))
                i += 1
            target_blocks().append({'list': items, 'ordered': ordered})
            continue

        # Regular paragraph
        target_blocks().append(_convert_inline_md(s, fn_map))
        i += 1

    if title:
        data['title'] = title
    elif detected_title:
        data['title'] = detected_title
    if abs_paras:
        data['abstract'] = '\n\n'.join(abs_paras)
    if abs_en_paras:
        data['abstract_en'] = '\n\n'.join(abs_en_paras)
    if thanks_paras:
        data['thanks'] = '\n\n'.join(thanks_paras)
    if appendix_blocks:
        data['appendix'] = appendix_blocks
    if not data['blocks']:
        data['blocks'] = [{'h': '1　绪论'}, '【待替换：撰写正文。】']

    # Apply optional frontmatter metadata, stage, evidence file, and BibTeX references (Markdown-First)
    for meta_key in ('name', 'author', 'school', 'college', 'course', 'major', 'teacher', 'date'):
        if isinstance(frontmatter.get(meta_key), str) and frontmatter[meta_key].strip():
            target_k = 'name' if meta_key == 'author' else meta_key
            data['meta'][target_k] = frontmatter[meta_key].strip()
    if isinstance(frontmatter.get('toc'), bool) and data.get('profile') == 'generic':
        data['toc'] = frontmatter['toc']
    if isinstance(frontmatter.get('evidence'), str) and frontmatter['evidence'].strip():
        ev_path = (md_file.parent / frontmatter['evidence'].strip()).resolve()
        if not ev_path.is_relative_to(md_file.parent):
            raise ValueError(f'frontmatter evidence 文件必须位于 Markdown 同目录内: {frontmatter["evidence"]}')
        if not ev_path.is_file():
            raise ValueError(f'frontmatter evidence 文件不存在: {frontmatter["evidence"]}')
        ev_data = json.loads(ev_path.read_text('utf-8-sig'))
        if isinstance(ev_data.get('claims'), list):
            data['claims'] = ev_data['claims']
        if isinstance(ev_data.get('sources'), list):
            data['sources'] = ev_data['sources']
        if isinstance(ev_data.get('data_bindings'), dict):
            data['data_bindings'] = ev_data['data_bindings']
        if isinstance(ev_data.get('stage'), str) and ev_data['stage'] in ('plan', 'draft', 'complete'):
            data['stage'] = ev_data['stage']
    if isinstance(frontmatter.get('refs'), str) and frontmatter['refs'].strip() and not data['references']:
        bib_path = (md_file.parent / frontmatter['refs'].strip()).resolve()
        if bib_path.is_relative_to(md_file.parent) and bib_path.is_file():
            import cite
            imported = cite.import_refs(bib_path)
            data['references'] = imported.get('references', [])
            if not data['sources']:
                data['sources'] = imported.get('sources', [])
    if frontmatter.get('stage') in ('plan', 'draft', 'complete') and data['claims'] and not any('【待替换' in str(c.get('text', '')) for c in data['claims']):
        data['stage'] = frontmatter['stage']

    # Auto-detect author-year citation style if references exist without numeric citations in body
    if data['references']:
        body_blob = '\n'.join(b for b in data['blocks'] if isinstance(b, str))
        has_numeric = bool(re.search(r'\[\d+(?:\s*[-–—,，]\s*\d+)*\]', body_blob))
        has_ay = bool(re.search(r'[（(][^）()]{2,80}(?:19|20)\d{2}[a-z]?[）)]', body_blob))
        if has_ay and not has_numeric:
            data['citation_style'] = 'author-year'
    if isinstance(frontmatter.get('preset'), str) and frontmatter['preset'].strip():
        import presets
        data = presets.apply_preset_to_draft(
            data,
            frontmatter['preset'].strip(),
            no_cover=bool(frontmatter.get('no_cover', False)),
            cohort=str(frontmatter.get('cohort', '')),
        )
    return data


def build_plan(docx_path, mode='track', author='修订助手'):
    raw = docx_path.read_bytes()
    sha = hashlib.sha256(raw).hexdigest()
    plan = dict(sha256=sha)
    if mode == 'track':
        plan.update(mode='track', author=author, replace={'【待替换：原稿中唯一出现的原句】': '【待替换：修改后的句子】'})
    elif mode == 'replace':
        plan.update(mode='replace', replace={'【待替换：原稿中唯一出现的原句】': '【待替换：修改后的句子】'})
    elif mode == 'comment':
        plan.update(author=author, comments=[dict(target='【待替换：原稿中唯一出现的锚点文字】', text='【待替换：批注意见】')])
    elif mode == 'clean':
        plan.update(clean=dict(metadata=True, comments=True, accept_revisions=True))
    else:
        raise ValueError('不支持的 plan mode: ' + str(mode))
    return plan


if __name__ == '__main__':
    import sys as _sys
    if hasattr(_sys.stdout, 'reconfigure'):
        try:
            _sys.stdout.reconfigure(encoding='utf-8', errors='replace')
        except Exception:
            pass
    ap = argparse.ArgumentParser(description='Generate schema-valid JSON scaffolds or import Markdown drafts.')
    ap.add_argument('--schema', action='store_true', help='Print compact schema cheat sheet and exit')
    ap.add_argument('--from-md', type=Path, help='Convert a Markdown manuscript (.md) into a draft JSON')
    ap.add_argument('--profile', choices=['generic', 'teacher'], default='generic')
    ap.add_argument('--preset', help='Apply a university/academic formatting rule preset (see presets.py list)')
    ap.add_argument('--cohort', default='', help='Applicable cohort/grade when using --preset (e.g. 2026届)')
    ap.add_argument('--no-cover', action='store_true', help='Disable generic cover in preset (for merging user template front pages)')
    ap.add_argument('--type', dest='doc_type', help='Cover document_type for generic/teacher (e.g. 实验报告)')
    ap.add_argument('--title', default=None)
    ap.add_argument('--plan-docx', type=Path, help='Generate template.py edit plan JSON prefilled with sha256')
    ap.add_argument('--plan-mode', choices=['track', 'replace', 'comment', 'clean'], default='track')
    ap.add_argument('--author', default='修订助手')
    ap.add_argument('--output', type=Path, help='Write JSON to this new file instead of stdout')
    a = ap.parse_args()

    if a.schema:
        payload = SCHEMA_GUIDE
    elif a.plan_docx:
        payload = build_plan(a.plan_docx, a.plan_mode, a.author)
    elif a.from_md:
        try:
            payload = from_markdown(a.from_md, 'teacher' if a.preset else a.profile, a.title, a.doc_type)
            if a.preset:
                import presets
                payload = presets.apply_preset_to_draft(payload, a.preset, no_cover=a.no_cover, cohort=a.cohort)
        except (OSError, ValueError) as exc:
            ap.error(str(exc))
    elif a.preset:
        try:
            import presets
            payload = presets.build_preset_draft(a.preset, title=a.title or '【待替换：论文题目】', no_cover=a.no_cover, cohort=a.cohort)
        except ValueError as exc:
            ap.error(str(exc))
    else:
        payload = build_draft(a.profile, a.title or '【待替换：论文或课设题目】', a.doc_type)

    text = json.dumps(payload, ensure_ascii=False, indent=2)
    if a.output:
        with a.output.open('x', encoding='utf-8') as fp:
            fp.write(text + '\n')
        print(json.dumps(dict(written=str(a.output), kind='plan' if a.plan_docx else 'draft'), ensure_ascii=False))
    else:
        print(text)

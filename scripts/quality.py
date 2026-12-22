"""Writing targets are editorial defaults. Count only unique narrative in the main chapters."""
import argparse
import json
import re

from docx.oxml.ns import qn
from docx.shared import Pt

# Labels separated by | are alternative headings in the teacher's examples.
PLANS = {
    'generic': [
        ('背景与目标', 800),
        ('需求', 1400),
        ('总体设计', 1800),
        ('详细设计', 2900),
        ('验证与讨论', 3100),
        ('总结', 1000),
    ]
}

_CAPTION_LINE_RE = re.compile(r'^(?:图|表|附图|附表|图A-|表A-)\s*\d+[\s　]')
_NOTE_LINE_RE = re.compile(r'^(?:注|图注|表注|Note)\s*[:：]', re.I)
_DISPLAY_EQ_TEXT_RE = re.compile(r'^\s*\((?:A-|附)?\d+\)\s*$')
_M_NS = '{http://schemas.openxmlformats.org/officeDocument/2006/math}'


def is_code_paragraph(p, style_name: str = '') -> bool:
    """Detect code-block paragraphs for both legacy ``ReportCode`` and v2.0 native shaded boxes."""
    if style_name == 'ReportCode':
        return True
    ppr = p._p.find(qn('w:pPr'))
    if ppr is None:
        return False
    shd = ppr.find(qn('w:shd'))
    if shd is not None:
        fill = (shd.get(qn('w:fill')) or '').strip().lower()
        if fill and fill not in ('auto', 'ffffff'):
            return True
    return False


def is_display_equation_paragraph(p, text: str) -> bool:
    """Return True if ``p`` is a standalone display equation paragraph (not inline math prose)."""
    if p._p.find(_M_NS + 'oMath') is None:
        return False
    return bool(_DISPLAY_EQ_TEXT_RE.match(text))


def is_body_paragraph(p, style_name: str, text: str, *, has_report_body: bool = False) -> bool:
    """Identify narrative body paragraphs across both legacy ``ReportBody`` and v2.0 native ``Normal`` docs."""
    if has_report_body:
        return style_name == 'ReportBody'
    if style_name not in ('Normal', 'Body Text', '正文'):
        return False
    stripped = text.strip()
    if not stripped:
        return False
    if is_code_paragraph(p, style_name):
        return False
    if p._p.find('.//' + qn('w:drawing')) is not None:
        return False
    if is_display_equation_paragraph(p, text):
        return False
    if _CAPTION_LINE_RE.match(stripped) or _NOTE_LINE_RE.match(stripped):
        return False
    # Exclude standalone bold code-block captions directly preceding a shaded code box
    nxt = p._p.getnext()
    if nxt is not None and nxt.tag == qn('w:p'):
        nxt_ppr = nxt.find(qn('w:pPr'))
        nxt_shd = nxt_ppr.find(qn('w:shd')) if nxt_ppr is not None else None
        if nxt_shd is not None and (nxt_shd.get(qn('w:fill')) or '').lower() not in ('', 'auto', 'ffffff'):
            if p.paragraph_format.keep_with_next and not p.paragraph_format.first_line_indent:
                return False
    return True


def plan(mode, draft):
    target = [10000, 13000]
    custom = 'body_target' in draft
    if custom:
        target = draft['body_target']
        if not (
            isinstance(target, list)
            and len(target) == 2
            and all(type(n) is int for n in target)
            and 0 < target[0] <= target[1]
            and str(draft.get('target_reason') or '').strip()
        ):
            raise ValueError('覆盖篇幅需给出 body_target 正整数范围及 target_reason 依据')
    chapters = PLANS[mode]
    total = sum(v for _, v in chapters)
    scale = sum(target) / 2 / total if custom else 1
    return dict(
        target=target,
        source=draft.get('target_reason') if custom else '写作建议',
        chapters=[dict(title=k.split('|')[0], budget=round(v * scale)) for k, v in chapters],
    )


def units(text):
    text = re.sub(r'https?://[^\s，。；）]+|\[\d+(?:\s*[-–—,，]\s*\d+)*\]', '', text)
    return re.findall(r'[\u3400-\u9fff]|[A-Za-z0-9]+(?:[._-][A-Za-z0-9]+)*', text)


def compact(text):
    return re.sub(r'\s+', '', text)


def main_paragraphs(doc, draft, *, ctx=None):
    """Share the same main-text boundary for metrics and evidence anchors."""
    blocks = draft.get('blocks')
    if blocks is not None:
        start = next((i for i, b in enumerate(blocks) if isinstance(b, dict) and 'h' in b and int(b.get('level', 1)) == 1), len(blocks))
        remaining = sum(
            1 if isinstance(b, str)
            else ((1 if str(b.get('lead') or '').strip() else 0) + 1) if ('figure' in b or 'table' in b)
            else len(b['list']) if 'list' in b
            else 0
            for b in blocks[start:]
        )
        heads = sum(isinstance(b, dict) and 'h' in b and int(b.get('level', 1)) == 1 for b in blocks)
    ref = compact(draft.get('reference_title', '参考文献'))
    started = False
    paras = ctx.paragraphs if ctx is not None else doc.paragraphs
    has_report_body = ('ReportBody' in ctx.style_names_set) if ctx is not None else ('ReportBody' in doc.styles)
    for i, p in enumerate(paras, 1):
        name = ctx.style_name(p) if ctx is not None else p.style.name
        ptxt = ctx.para_text(p) if ctx is not None else p.text
        if name == 'Heading 1':
            title = compact(ptxt)
            if title in ('摘要', 'Abstract'):
                continue
            if title == ref or re.fullmatch(r'(?:第?[0-9一二三四五六七八九十]+[章.、．]?)?(参考文献|附录.*|致谢)', title):
                break
            if blocks is not None:
                if not heads:
                    break
                heads -= 1
            started = True
            yield i, p
        elif started and is_body_paragraph(p, name, ptxt, has_report_body=has_report_body):
            if blocks is not None:
                if not remaining:
                    continue
                remaining -= 1
            yield i, p


def body_metrics(doc, mode, draft, errors, review, rules=None, *, ctx=None):
    goals = (
        dict(target=rules.get('words'), source='本次要求' if 'words' in rules else '未限定')
        if mode == 'teacher'
        else plan(mode, draft)
    )
    chapters, seen = [], set()
    repeats = 0
    sentences = set()
    if mode == 'generic' and 'body_target' not in draft:
        goals = dict(target=None, source='未限定')
    for i, p in main_paragraphs(doc, draft, ctx=ctx):
        sname = ctx.style_name(p) if ctx is not None else p.style.name
        ptxt = ctx.para_text(p) if ctx is not None else p.text
        if sname == 'Heading 1':
            chapters.append(dict(title=ptxt, units=0, paragraphs=0))
            continue
        tokens = units(ptxt)
        if not tokens:
            continue
        key = tuple(tokens)
        if key in seen:
            repeats += len(tokens)
            if len(tokens) >= 40:
                review.append(f'第{i}段与前文重复，核查后重写或删除')
            continue
        seen.add(key)
        n = len(tokens)
        for sentence in re.split(r'[。！？!?\n]', ptxt):
            words = tuple(units(sentence))
            if len(words) < 35:
                continue
            if words in sentences:
                repeats += len(words)
                n -= len(words)
            sentences.add(words)
        chapters[-1]['units'] += max(n, 0)
        chapters[-1]['paragraphs'] += int(n > 0)
    total = sum(c['units'] for c in chapters)
    if repeats >= 100:
        review.append(f'重复段落或长句共{repeats}字，已排除，核对是否存在填充')
    lo, hi = goals['target'] or (None, None)
    custom = 'body_target' in draft
    if mode not in ('generic', 'teacher'):
        if len(chapters) != len(PLANS[mode]):
            errors.append(f'内置模板应有{len(PLANS[mode])}个正文主章，实有{len(chapters)}个')
        for i, ((names, _), goal) in enumerate(zip(PLANS[mode], goals['chapters'])):
            if i >= len(chapters):
                break
            c = chapters[i]
            if not any(s in compact(c['title']) for s in names.split('|')):
                review.append(f"核对第{i+1}章标题、顺序及内容，应覆盖{goal['title']}")
            c['budget'] = goal['budget']
            if c['units'] < 0.6 * c['budget']:
                review.append(f"{c['title']}仅{c['units']}字，建议约{c['budget']}字，按评分项核对分析深度")
    for c in chapters:
        if not c['units']:
            errors.append('主章缺少叙述正文 ' + c['title'])
    if not chapters:
        errors.append('无法识别主章，请核对一级标题和正文样式')
    if mode != 'teacher' and lo is not None and total < lo:
        dest = errors if custom else review
        dest.append(f'正文{total}字，距目标下限还差{lo-total}字，核对篇幅依据与内容深度')
    if mode != 'teacher' and hi is not None and total > hi:
        (errors if custom else review).append(f'正文{total}字，超过目标上限{hi}字，核对篇幅和冗余')
    return dict(units=total, excluded_repeats=repeats, target=goals['target'], source=goals['source'], chapters=chapters)


def val(node, key='val'):
    return node.get(qn('w:' + key)) if node is not None else None


def check_tables(
    doc,
    mode,
    errors,
    body_index=1,
    table_style='three',
    table_aligns=None,
    rules=None,
    appendix_numbering='continuous',
    table_header_aligns=None,
):
    """Inspect the generated body section, excluding the front and back forms."""
    import teacher as _teacher
    count = 0
    main_count = 0
    app_count = 0
    align_code = {'left': 0, 'center': 1, 'right': 2, 'justify': 3}
    th_st = _teacher.style(rules or {}, 'table_header') if mode == 'teacher' else None
    tc_st = _teacher.style(rules or {}, 'table_cell') if mode == 'teacher' else None
    section = 0
    sections = {}
    for el in doc._element.body:
        if el.tag == qn('w:p') and el.xpath('./w:pPr/w:sectPr'):
            section += 1
        if el.tag == qn('w:tbl'):
            sections[el] = section
    for table in doc.tables:
        t = table._tbl
        prev = t.getprevious()
        if sections.get(t) != body_index:
            continue
        caption = ''.join(prev.xpath('.//w:t/text()')) if prev is not None and prev.tag == qn('w:p') else ''
        count += 1
        app_hit = None
        if appendix_numbering == 'prefix':
            app_hit = re.match(r'^附表\s*(\d+)\s+', caption)
        elif appendix_numbering == 'alpha':
            app_hit = re.match(r'^表A-(\d+)\s+', caption)
        if app_hit:
            app_count += 1
            label = ('表A-' if appendix_numbering == 'alpha' else '附表') + str(app_count)
            if int(app_hit[1]) != app_count:
                errors.append(label + ' 表题缺失或编号不连续')
        else:
            hit = re.match(r'^表\s*(\d+)\s+', caption)
            main_count += 1
            label = '表' + str(main_count)
            if not hit or int(hit[1]) != main_count:
                errors.append(label + ' 表题缺失或编号不连续')

        def bad(msg):
            errors.append(label + ' ' + msg)

        def edges(nodes, allowed, required=()):
            found = set()
            for b in nodes:
                side = b.tag.split('}')[-1]
                kind = val(b)
                if kind in ('none', 'nil'):
                    continue
                if side not in allowed or kind != 'single' or val(b, 'sz') != str(allowed[side]) or val(b, 'color') not in (None, '000000', 'auto'):
                    bad(f'不符合本次表格边框要求 {side}={kind}，核对线型、位置、颜色和粗细')
                if side in found:
                    bad('边框重复 ' + side)
                found.add(side)
            for s in required:
                if s not in found:
                    bad('缺少实线 ' + s)

        if table_style == 'three':
            edges(t.xpath('./w:tblPr/w:tblBorders/*'), {'top': 12, 'bottom': 12}, ('top', 'bottom'))
        else:
            allowed = {k: 4 for k in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV')} if table_style == 'grid' else {}
            edges(t.xpath('./w:tblPr/w:tblBorders/*'), allowed, allowed)
        if t.xpath('./w:tblPr/w:tblStyle | .//w:tblPrEx/w:tblBorders | .//w:pBdr'):
            bad('存在可能覆盖指定线型的表格样式、行或段落边框')
        if len(table.rows) < 2:
            bad('缺少数据行')
        if not t.xpath('./w:tr[1]/w:trPr/w:tblHeader'):
            bad('表头未设为重复标题行')
        expected_aligns = table_aligns[count - 1] if table_aligns and count - 1 < len(table_aligns) else None
        expected_h_aligns = table_header_aligns[count - 1] if table_header_aligns and count - 1 < len(table_header_aligns) else None
        for i, row in enumerate(table.rows):
            row_st = (th_st if i == 0 else tc_st) if mode == 'teacher' else None
            for col_idx, c in enumerate(row.cells):
                allowed = {}
                if i == 0:
                    allowed.update(top=12, bottom=6)
                if i == 1:
                    allowed['top'] = 6
                if i == len(table.rows) - 1:
                    allowed['bottom'] = 12
                cells = c._tc.xpath('./w:tcPr/w:tcBorders/*')
                if table_style != 'three':
                    allowed = {k: 4 for k in ('top', 'left', 'bottom', 'right')} if table_style == 'grid' else {}
                    edges(cells, allowed, allowed)
                else:
                    edges(cells, allowed, ('bottom',) if i == 0 else ())
                if any(e.tag.split('}')[-1] in allowed and val(e) in ('nil', 'none') for e in cells):
                    bad('单元格显式关闭了必需横线')
                if c.vertical_alignment != 0:
                    bad('单元格须顶端对齐')
                if i == 0:
                    default_align = align_code[th_st['align']] if th_st else align_code['center']
                    want_align = align_code[expected_h_aligns[col_idx]] if expected_h_aligns and col_idx < len(expected_h_aligns) else default_align
                else:
                    default_align = align_code[tc_st['align']] if tc_st else align_code['left']
                    want_align = align_code[expected_aligns[col_idx]] if expected_aligns and col_idx < len(expected_aligns) else default_align
                for p in c.paragraphs:
                    if p.alignment != want_align:
                        bad('表中文字对齐方式不符')
                    for r in p.runs:
                        if not r.text.strip():
                            continue
                        if row_st:
                            want_cn, want_pt, want_bold = row_st['cn'], row_st['pt'], row_st['bold']
                            if r.font.size != Pt(want_pt) or val(r._r.find(qn('w:rPr') + '/' + qn('w:rFonts')), 'eastAsia') != want_cn or bool(r.bold) != want_bold:
                                bad('表头或表文的字体字号错误')
                        else:
                            cn = '黑体' if i == 0 else '宋体'
                            if r.font.size != Pt(10.5) or val(r._r.find(qn('w:rPr') + '/' + qn('w:rFonts')), 'eastAsia') != cn:
                                bad('表头或表文的字体字号错误')
    return count


if __name__ == '__main__':
    parser = argparse.ArgumentParser()
    parser.add_argument('--plan', choices=PLANS, required=True)
    print(json.dumps(plan(parser.parse_args().plan, {}), ensure_ascii=False, indent=2))

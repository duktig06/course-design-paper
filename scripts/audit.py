"""Read-only structural, typography, navigation, and evidence checks for generated DOCX files.

Note:
    A passing exit status confirms automated structural and process-level checks only;
    it is not a substitute for visual print-preview inspection or factual verification
    against original sources.
"""
from __future__ import annotations

import argparse
import hashlib
import json
import re
import zipfile
from pathlib import Path
from typing import Any

from docx import Document
from docx.oxml.ns import qn
from docx.shared import Pt
from lxml import etree

import evidence
import native
import teacher
from citation_tokens import plain_rich, resolve_draft_ir
from quality import body_metrics, check_tables
from report import MARGINS, NAMES

MAX_DOCX_UNCOMPRESSED_BYTES = 250_000_000
PLACEHOLDER_PATTERN = re.compile(
    r'【写作提示】|【示例说明】|【待替换|【待插入本届学校原表|［在此填写题目］|［说明研究问题'
    r'|关键词一；关键词二|XXX{2,}|待填写|待替换|待补充|待核实|\{ref\}|\[TODO'
)


def attr(element: Any, key: str) -> str | None:
    """Return a WordprocessingML ``w:<key>`` attribute from an XML element, or ``None``."""
    if element is None:
        return None
    return element.get(qn('w:' + key))


def _compact(text: str) -> str:
    """Remove all whitespace from ``text`` for resilient heading comparisons."""
    return re.sub(r'\s', '', text)


def _field_instr(paragraph: Any) -> str:
    """Concatenate all Word field instruction strings (``w:instrText``) in a paragraph."""
    return ' '.join(paragraph._p.xpath('.//w:instrText/text()'))


def _check_toc_entry_styles(
    paragraph: Any,
    entry_index: int,
    level: int,
    mode: str,
    settings: dict[str, Any],
    errors: list[str],
) -> None:
    """Validate font, size, boldness, and line spacing on a single TOC entry paragraph."""
    if mode == 'teacher' and ('toc_l' + str(level)) in settings:
        spec = teacher.style(settings, 'toc_l' + str(level))
        want_line = Pt(spec['exact']) if 'exact' in spec else spec['multiple']
        tolerance = 1 / 480 if 'exact' not in spec else 318
        actual_line = paragraph.paragraph_format.line_spacing
        if actual_line is None or abs(actual_line - want_line) > tolerance:
            errors.append(f'目录第{entry_index}项行距不符')
        for run_el in paragraph._p.xpath('.//w:r[w:t]'):
            text_val = ''.join(run_el.xpath('.//w:t/text()')).strip()
            if not text_val:
                continue
            size_ok = attr(run_el.find('w:rPr/w:sz', run_el.nsmap), 'val') == str(int(round(spec['pt'] * 2)))
            font_ok = attr(run_el.find('w:rPr/w:rFonts', run_el.nsmap), 'eastAsia') == spec['cn']
            bold_el = run_el.find('w:rPr/w:b', run_el.nsmap)
            is_bold = bold_el is not None and attr(bold_el, 'val') not in ('0', 'false')
            if not size_ok or not font_ok or is_bold != spec['bold']:
                errors.append(f'目录第{entry_index}项字体字号或加粗不符')

    if mode == 'data':
        pf = paragraph.paragraph_format
        if level == 1 and any(v != Pt(7) for v in (pf.space_before, pf.space_after)):
            errors.append('数据结构目录一级段前后应各半行')
        if level == 2 and pf.line_spacing != 1.5:
            errors.append('数据结构目录二级行距')

    if mode in ('image', 'data'):
        expected_sz = '28' if (level == 1 or mode == 'image') else '24'
        expected_cn = '黑体' if level == 1 else '宋体'
        for run_el in paragraph._p.xpath('.//w:r[w:t]'):
            actual_sz = attr(run_el.find('w:rPr/w:sz', run_el.nsmap), 'val')
            actual_cn = attr(run_el.find('w:rPr/w:rFonts', run_el.nsmap), 'eastAsia')
            if actual_sz != expected_sz or actual_cn != expected_cn:
                errors.append('目录标题与页码字体字号不符')

    if mode == 'image':
        spacing = paragraph.paragraph_format.line_spacing
        if spacing is None or spacing != Pt(24):
            errors.append('目录条目行距应固定24磅')


def navigation(
    doc: Document,
    mode: str,
    settings: dict[str, Any],
    layout: dict[str, Any] | None,
    errors: list[str],
    warnings: list[str],
    d: dict[str, Any] | None = None,
    allow_uncached_toc: bool = False,
) -> None:
    """Validate section breaks, headers, Roman/Arabic page numbering, and Word TOC fields.

    When ``allow_uncached_toc`` is ``True`` (Tier 2 ``DraftNoPagination`` mode without
    LibreOffice), missing cached page numbers in TOC entries are reported as a review
    warning rather than a blocking error, while TOC structure, styles, right-tab dot
    leaders, and ``PAGEREF`` bookmarks are still strictly checked.
    """
    depth = settings.get('toc_depth', 2 if mode in ('cloud', 'data') else 3)
    show_total = settings.get('show_total', mode in ('cloud', 'data'))
    paragraphs = doc.paragraphs

    sec_kinds, body_index = teacher.layout_sections(d, settings)
    abs_pnum = settings.get(
        'abstract_page_num',
        'roman' if settings.get('abstract_layout', 'inline') == 'separate' else 'none',
    )
    toc_pnum = settings.get('toc_page_num', 'none')
    header_spec = teacher.normalize_header(settings['header']) if settings.get('header') else None

    if len(doc.sections) <= body_index:
        errors.append('正文需要与前置页分节')
        return
    if len(doc.sections) != (3 if mode == 'image' else body_index + 1):
        warnings.append('额外分节请核对正文是否连续及总页数范围')

    for sec_idx, section in enumerate(doc.sections):
        sec_kind = sec_kinds[sec_idx] if sec_idx < len(sec_kinds) else 'extra'
        pg_num = section._sectPr.find(qn('w:pgNumType'))

        if sec_idx == body_index:
            if section.footer.is_linked_to_previous or attr(pg_num, 'start') != '1':
                errors.append('正文必须独立起节、断开页脚链接并从1编号')
            sec_type = attr(section._sectPr.find(qn('w:type')), 'val')
            if sec_type not in (None, 'nextPage'):
                errors.append('正文未用下一页分节')
            if header_spec:
                hdr_txt = ''.join(p.text for p in section.header.paragraphs).strip()
                if hdr_txt != header_spec['text']:
                    errors.append('正文页眉文字与规范不符')
                if section.header.is_linked_to_previous and body_index > 0:
                    errors.append('正文页眉未断开与前节链接')

        if section.footer.is_linked_to_previous:
            continue

        footer_code = ' '.join(_field_instr(p) for p in section.footer.paragraphs)
        if sec_idx != body_index:
            expect_roman = (
                (sec_kind == 'abstract' and abs_pnum in ('roman', 'lower_roman'))
                or (
                    sec_kind == 'toc'
                    and toc_pnum in ('roman_restart', 'roman_continue', 'lower_roman_restart', 'lower_roman_continue')
                )
            )
            if expect_roman:
                is_lower = (
                    (sec_kind == 'abstract' and abs_pnum == 'lower_roman')
                    or (sec_kind == 'toc' and toc_pnum.startswith('lower_'))
                )
                want_fmt = 'lowerRoman' if is_lower else 'upperRoman'
                if attr(pg_num, 'fmt') != want_fmt:
                    errors.append(f'第{sec_idx+1}节({sec_kind})罗马数字页码大小写不符(应为 {want_fmt})')
                if sec_kind == 'toc' and toc_pnum in ('roman_restart', 'lower_roman_restart') and attr(pg_num, 'start') != '1':
                    errors.append('目录罗马数字页码应从 I/i 重新编号')
                if sec_kind == 'abstract' and attr(pg_num, 'start') != '1':
                    errors.append('摘要罗马数字页码应从 I/i 开始编号')
                if not re.search(r'\bPAGE\b', footer_code):
                    errors.append(f'第{sec_idx+1}节({sec_kind})缺少 PAGE 域')
                continue

            has_page_fields = bool(re.search(r'\b(?:PAGE|NUMPAGES|SECTIONPAGES)\b', footer_code))
            has_digits = any(re.search(r'\d', p.text) for p in section.footer.paragraphs)
            if has_page_fields or has_digits:
                errors.append('前置页或末尾评审表不应有正文页码')
            continue

        if not re.search(r'\bPAGE\b', footer_code):
            errors.append('缺少 PAGE 域')
        if re.search(r'\bNUMPAGES\b', footer_code):
            errors.append('整份文档总页数误作正文总页数')
        if show_total and not re.search(r'\bSECTIONPAGES\b', footer_code):
            errors.append('缺少本节总页数 SECTIONPAGES')

        for p in section.footer.paragraphs:
            if not _field_instr(p):
                continue
            if p.alignment != 1:
                errors.append('页码没有居中')
            if mode == 'image' and any(
                r.text and (r.font.name != '宋体' or not r.font.size or r.font.size.pt != 9)
                for r in p.runs
            ):
                errors.append('图像课页码须为宋体小五')
            if show_total and layout:
                digits = re.findall(r'\d+', p.text)
                if len(digits) != 2 or int(digits[-1]) != layout['body_pages']:
                    errors.append('页脚缓存总数与渲染不符')

    if layout:
        if layout['body_last'] - layout['body_first'] + 1 != layout['body_pages']:
            errors.append('正文页数计算有误')
        if mode == 'image' and not 15 <= (layout.get('main_pages') or 0) <= 25:
            errors.append('图像课正文应为15～25页')
        if layout['body_last'] + (1 if mode == 'image' else 0) != layout['physical_pages']:
            warnings.append('检查末尾未编号页')
        warnings.extend(layout.get('review', []))
    else:
        warnings.append('未提供 layout.json，实际页码、跨页和篇幅尚未验证')

    if not settings.get('toc', True):
        if any(re.search(r'\bTOC\b', _field_instr(p)) or _compact(p.text) == '目录' for p in paragraphs):
            errors.append('要求不设目录，发现目录')
        return

    title_indices = [i for i, p in enumerate(paragraphs) if _compact(p.text) == '目录']
    toc_indices = [i for i, p in enumerate(paragraphs) if re.fullmatch('toc[123]', _compact(p.style.name).lower())]
    if len(title_indices) != 1 or not toc_indices:
        errors.append('缺少独立目录标题或自动目录条目')
        return

    split = next((i for i, p in enumerate(paragraphs) if i > title_indices[0] and p._p.xpath('./w:pPr/w:sectPr')), None)
    if split is None or not (title_indices[0] < toc_indices[0] <= toc_indices[-1] <= split):
        errors.append('目录位置或正文分节错误')

    toc_is_separate = 'toc' in sec_kinds and sec_kinds.index('toc') > 0
    if settings.get('cover', True) and not toc_is_separate and not paragraphs[title_indices[0]].paragraph_format.page_break_before:
        errors.append('目录须单独起页')

    title_para = paragraphs[title_indices[0]]
    if mode == 'teacher' and 'toc_title' in settings:
        teacher.format_or_check(title_para, teacher.style(settings, 'toc_title'), errors, '目录标题')
    elif title_para.alignment != 1:
        errors.append('目录标题未居中')

    if mode in ('data', 'image'):
        is_data = mode == 'data'
        if title_para.paragraph_format.line_spacing != 1:
            errors.append('目录标题行距不符')
        expected_gap = Pt(9 if is_data else 6)
        if any(v != expected_gap for v in (title_para.paragraph_format.space_before, title_para.paragraph_format.space_after)):
            errors.append('目录标题段间距不符')
        for r in title_para.runs:
            if not r.text.strip():
                continue
            cn_font = attr(r._r.find(qn('w:rPr') + '/' + qn('w:rFonts')), 'eastAsia') if r._r.rPr is not None else None
            if cn_font != ('宋体' if is_data else '黑体') or r.font.size != Pt(18 if is_data else 16) or (is_data and not r.bold):
                errors.append('目录标题字号或字体不符')

    if not re.search(r'TOC\s+\\o\s+"1-' + str(depth) + '"', _field_instr(paragraphs[toc_indices[0]])):
        errors.append('无原生目录域或层级不匹配')

    desired: list[tuple[str, int, list[str]]] = []
    seen_appendix = False
    for p in paragraphs:
        sname = p.style.name
        if sname.startswith('Heading ') and sname[-1] in '123':
            level = int(sname[-1])
        elif _compact(p.text) in ('摘要', '内容摘要') and p._p.xpath('./w:pPr/w:outlineLvl'):
            level = 1
        else:
            continue
        if level > depth:
            continue
        heading_compact = _compact(p.text)
        if mode == 'data' and (seen_appendix or (heading_compact.startswith('附录') and heading_compact != '附录')):
            errors.append('数据结构目录只能显示附录总项')
        seen_appendix = seen_appendix or heading_compact == '附录'
        bookmarks = p._p.xpath('./w:bookmarkStart/@w:name')
        desired.append((heading_compact, level, bookmarks))

    if len(toc_indices) != len(desired):
        errors.append('目录与正文标题数量不一致')
    if layout and len(layout['entries']) != len(toc_indices):
        errors.append('渲染目录数量不符')

    last_page = 0
    warned_uncached_toc = False
    for entry_idx, (para_idx, (heading, level, bookmarks)) in enumerate(zip(toc_indices, desired), 1):
        p = paragraphs[para_idx]
        entry_text, sep, page_str = p.text.rpartition('\t')
        if not sep:
            errors.append(f'目录第{entry_idx}项无页码缓存或右定位符')
            continue

        page_digits = page_str.strip()
        page_num: int | None = None
        if page_digits.isdigit():
            page_num = int(page_digits)
        elif allow_uncached_toc and layout is None:
            if not warned_uncached_toc:
                warnings.append('目录页码尚未经 LibreOffice 缓存（Tier 2 模式），请在 Microsoft Word / WPS 中右键目录选择「更新整个目录」')
                warned_uncached_toc = True
        else:
            errors.append(f'目录第{entry_idx}项无页码缓存或右定位符')
            continue

        if _compact(entry_text) != heading or int(p.style.name[-1]) != level:
            errors.append(f'目录第{entry_idx}项与正文不符')
        if page_num is not None:
            if page_num < max(1, last_page):
                errors.append('目录页码倒退或为零')
            last_page = page_num

        _check_toc_entry_styles(p, entry_idx, level, mode, settings, errors)

        tabs = p._p.xpath('./w:pPr/w:tabs/w:tab') + list(p.style.element.iter(qn('w:tab')))
        if not any(attr(t, 'val') == 'right' and attr(t, 'leader') == 'dot' for t in tabs):
            errors.append('目录缺右对齐点引导符')

        pageref_match = re.search(r'PAGEREF\s+(\w+)', _field_instr(p))
        if not pageref_match or pageref_match[1] not in bookmarks:
            errors.append(f'目录第{entry_idx}项引用书签无效')

        if layout and page_num is not None and (entry_idx - 1) < len(layout['entries']):
            rendered = layout['entries'][entry_idx - 1]
            if (heading, level, page_num) != (_compact(rendered['title']), rendered['level'], rendered['page']):
                errors.append(f'目录第{entry_idx}项与实际分页不符')


def draft_digest(d: dict[str, Any]) -> str:
    """Compute a deterministic SHA-256 digest of draft content excluding pagination caches."""
    data = {k: v for k, v in d.items() if k not in ('pages', 'body_pages')}
    raw = json.dumps(data, sort_keys=True, ensure_ascii=False, separators=(',', ':')).encode('utf-8')
    return hashlib.sha256(raw).hexdigest()


def _check_archive_security(path: Path | str, errors: list[str], warnings: list[str]) -> None:
    """Inspect raw OOXML archive parts for macros, external links, revisions, and path leaks."""
    with zipfile.ZipFile(path) as archive:
        if sum(info.file_size for info in archive.infolist()) > MAX_DOCX_UNCOMPRESSED_BYTES:
            raise ValueError('Inspect oversized file manually')
        for name in archive.namelist():
            if name.startswith(('word/embeddings/', 'word/activeX/')) or name.endswith('vbaProject.bin'):
                errors.append('检查嵌入对象或宏')
            if not name.endswith(('.rels', '.xml')):
                continue
            raw_bytes = archive.read(name)
            root = etree.fromstring(raw_bytes, etree.XMLParser(resolve_entities=False, no_network=True))
            if name.endswith('.rels'):
                for rel in root:
                    if rel.get('TargetMode') == 'External':
                        is_http = rel.get('Target', '').startswith(('https://', 'http://'))
                        if not rel.get('Type', '').endswith('/hyperlink') or not is_http:
                            errors.append('检查外部资源引用')
                continue
            has_tracking = root.xpath(
                '//*[local-name()="comment" or local-name()="ins" or local-name()="del"'
                ' or local-name()="moveFrom" or local-name()="moveTo" or contains(local-name(),"PrChange")]'
            )
            if has_tracking:
                errors.append('有批注或修订，提交前处理')
            if re.search(r'(/Users/|[A-Za-z]:\\Users\\|/home/|file:/)', raw_bytes.decode('utf-8', 'ignore'), re.I):
                warnings.append('核查本地路径 ' + name)


def _check_exhibits_and_equations(
    doc: Document,
    d: dict[str, Any],
    opts: dict[str, Any],
    rules: dict[str, Any],
    custom: bool,
    body_tables: int | None,
    errors: list[str],
    warnings: list[str],
) -> None:
    """Validate figure/table captions, lead references, notes, analysis, and equation references."""
    paragraphs = doc.paragraphs
    app_num = opts.get('appendix_numbering', 'continuous')
    items = d['blocks'] + d.get('appendix', [])
    if body_tables != sum(isinstance(e, dict) and 'table' in e for e in items):
        errors.append('正文表格与编号表题数量不一致')

    exhibit_groups = (
        [(items, False)]
        if app_num == 'continuous'
        else [(d['blocks'], False), (d.get('appendix', []), True)]
    )
    for group_items, is_app in exhibit_groups:
        for ex_kind, base_label in (('figure', '图'), ('table', '表')):
            if is_app:
                prefix = (
                    ('图A-' if ex_kind == 'figure' else '表A-')
                    if app_num == 'alpha'
                    else ('附图' if ex_kind == 'figure' else '附表')
                )
            else:
                prefix = base_label
            exhibits = [b for b in group_items if isinstance(b, dict) and ex_kind in b]
            for j, block in enumerate(exhibits, 1):
                ref = prefix + str(j)
                cap = plain_rich(ref + '　' + block[ex_kind], ref=ref, short=False, appendix_numbering=app_num)
                hits = [i for i, p in enumerate(paragraphs) if p.text == cap]
                if len(hits) != 1:
                    errors.append('题注缺失或重复 ' + ref)
                    continue
                k = hits[0]
                lead_pos = k - (2 if ex_kind == 'figure' else 1)
                if lead_pos < 0 or not re.search(re.escape(ref) + r'(?!\d)', paragraphs[lead_pos].text):
                    errors.append('缺少前文引用 ' + ref)

                cap_para = paragraphs[k]
                pf = cap_para.paragraph_format
                if custom:
                    teacher.format_or_check(cap_para, teacher.style(rules, 'caption'), errors, ref)
                elif cap_para.alignment != 1 or pf.line_spacing != 1 or pf.space_before != Pt(3) or pf.space_after != Pt(3):
                    errors.append('题注应居中单倍行距且段前后各3磅 ' + ref)

                if not custom:
                    for run in cap_para.runs:
                        if run.text:
                            cn = attr(run._r.find(qn('w:rPr') + '/' + qn('w:rFonts')), 'eastAsia')
                            if run.font.size != Pt(10.5) or cn != '宋体':
                                errors.append('题注应宋体五号 ' + ref)

                analysis_idx = k + 1 + int(bool(block.get('note')))
                expected_analysis = plain_rich(block['analysis'], ref=ref, short=False, appendix_numbering=app_num)
                if analysis_idx >= len(paragraphs) or paragraphs[analysis_idx].text != expected_analysis:
                    errors.append('核对图表后分析 ' + ref)

                if block.get('note'):
                    expected_note = plain_rich('注：' + block['note'], ref=ref, short=False, appendix_numbering=app_num)
                    if k + 1 >= len(paragraphs) or paragraphs[k + 1].text != expected_note:
                        errors.append('图表注释缺失 ' + ref)
                    elif custom and 'table_note' in rules:
                        teacher.format_or_check(paragraphs[k + 1], teacher.style(rules, 'table_note'), errors, ref + '注释')

                if ex_kind == 'figure' and not paragraphs[k - 1]._p.xpath('.//w:drawing'):
                    errors.append('图片未在题注前 ' + ref)
                if ex_kind == 'table':
                    next_el = paragraphs[k]._p.getnext()
                    if next_el is None or next_el.tag != qn('w:tbl'):
                        errors.append('表题与表体分离 ' + ref)

    eq_groups = (
        [(items, False)]
        if app_num == 'continuous'
        else [(d['blocks'], False), (d.get('appendix', []), True)]
    )
    for eq_items, is_app in eq_groups:
        eq_blocks = [e for e in eq_items if isinstance(e, dict) and ('equation' in e or 'math' in e or 'latex' in e)]
        for j, _ in enumerate(eq_blocks, 1):
            tag_str = (f'式(A-{j})' if app_num == 'alpha' else f'附式({j})') if is_app else f'式({j})'
            if not any(tag_str in p.text for p in paragraphs if p.style.name == 'ReportBody'):
                warnings.append(f'公式{j}缺正文引用，请核对{tag_str}及变量说明')


def _build_diagnostics(errors: list[str], warnings: list[str]) -> list[dict[str, str]]:
    """Convert plain errors/warnings into locatable structured diagnostics with fix hints."""
    rules_map = [
        ('公式语法错误', 'FORMULA_SYNTAX', '修正对应块的 LaTeX 语法或运行 run.py formula check 定位'),
        ('公式过宽', 'FORMULA_TOO_WIDE', '使用 \\begin{aligned} ... \\\\ ... \\end{aligned} 拆分为多行公式'),
        ('公式转换数量不符', 'FORMULA_COUNT_MISMATCH', '核对草稿公式块与行内 {math:...} 是否全部成功转为 OMML'),
        ('公式原始源码', 'FORMULA_SOURCE_MISSING', '使用最新版本 report.py 重新生成以保留公式源码'),
        ('数据绑定', 'DATA_BINDING_ERROR', '核对 data_bindings 相对路径、字段路径及文件 sha256'),
        ('语义交叉引用', 'LABEL_REF_ERROR', '检查目标块的 label 命名或修正 {fig/tab/eq/sec:label} 引用'),
        ('题注缺失或重复', 'CAPTION_MISMATCH', '确保每个图表题注唯一且与草稿一致'),
        ('图片超出', 'IMAGE_OVERFLOW', '减小图片 width 或让生成器按版心自动缩放'),
        ('图片未与题注绑定', 'FIGURE_CAPTION_UNBOUND', '在图片段落设置 keep_with_next=True 避免图注分页'),
        ('标题未与后续正文绑定', 'HEADING_ORPHAN_RISK', '在标题段落设置 keep_with_next=True 避免章标题孤立在页尾'),
        ('孤行控制', 'WIDOW_CONTROL_DISABLED', '为正文段落开启 widowControl 防止单行孤立跨页'),
        ('目录', 'TOC_ISSUE', '更新 Word 目录域或运行 preview.py 回填目录页码'),
        ('文献', 'CITATION_ISSUE', '核对 references、sources 与正文引用编号一致性'),
        ('论点', 'EVIDENCE_ISSUE', '补齐 claims 的正文定位、cite_ids 或实测输入输出'),
        ('批注或修订', 'TRACKING_RESIDUE', '在提交副本中清理已处理批注并接受确认后的修订'),
        ('占位符', 'PLACEHOLDER_RESIDUE', '替换所有【待替换】/TODO 占位文字'),
    ]
    out: list[dict[str, str]] = []
    for severity, items in (('error', errors), ('warning', warnings)):
        for msg in items:
            code, hint = ('AUDIT_ERROR', '根据报错定位修改草稿或版式后重新编译校验') if severity == 'error' else ('AUDIT_WARNING', '人工复核该提示并在必要时调整')
            for needle, c, h in rules_map:
                if needle in msg:
                    code, hint = c, h
                    break
            loc_m = re.search(r'(第\d+节|段\d+|blocks\[\d+\]|appendix\[\d+\]|表\d+|图\d+|公式\d+|文献\d+|论点\d+)', msg)
            out.append({
                'code': code,
                'severity': severity,
                'location': loc_m.group(1) if loc_m else 'document',
                'message': msg,
                'fix_hint': hint,
            })
    return out


def _check_layout_safeguards(
    doc: Document,
    margins: list[float] | tuple[float, ...],
    is_our_doc: bool,
    errors: list[str],
    warnings: list[str],
) -> None:
    """Verify automated layout protections: figure-caption binding, heading binding, image bounds, widow control."""
    body_w_cm = 21.0 - sum(margins[2:])
    body_h_cm = 29.7 - sum(margins[:2])
    for idx, shape in enumerate(doc.inline_shapes, 1):
        w_cm = shape.width.cm if shape.width is not None else 0.0
        h_cm = shape.height.cm if shape.height is not None else 0.0
        if w_cm > body_w_cm + 0.08:
            errors.append(f'图{idx}图片超出页边距版心宽度（{w_cm:.2f}cm > {body_w_cm:.2f}cm）')
        if h_cm > body_h_cm + 0.08:
            errors.append(f'图{idx}图片超出页面版心高度（{h_cm:.2f}cm > {body_h_cm:.2f}cm）')

    for i, p in enumerate(doc.paragraphs, 1):
        sname = p.style.name if p.style else ''
        if sname in ('Heading 1', 'Heading 2', 'Heading 3') and p.text.strip():
            if not p.paragraph_format.keep_with_next:
                msg = f'段{i}标题未与后续正文绑定(keep_with_next)，可能单独出现在页尾'
                (errors if is_our_doc else warnings).append(msg)
        if p._p.xpath('.//w:drawing') and is_our_doc:
            if not p.paragraph_format.keep_with_next:
                errors.append(f'段{i}图片未与题注绑定(keep_with_next)，可能导致图片与题注分页')
        if sname == 'ReportBody' and p.text.strip():
            wc = p._p.find(qn('w:pPr') + '/' + qn('w:widowControl'))
            if wc is not None and attr(wc, 'val') in ('0', 'false'):
                warnings.append(f'段{i}正文显式关闭了孤行控制(widowControl)')


def check(
    path: Path | str,
    d: dict[str, Any] | None = None,
    layout: dict[str, Any] | None = None,
    profile: str | None = None,
    base_dir: Path | None = None,
) -> dict[str, Any]:
    """Run full read-only audit on ``path`` and return structured findings.

    Args:
        path: Path to the ``.docx`` file to inspect.
        d: Optional parsed draft JSON used to generate the document.
        layout: Optional parsed ``layout.json`` produced by ``preview.py``.
        profile: Optional built-in profile override when ``d`` is omitted.
        base_dir: Base directory for resolving relative local source files.

    Returns:
        Dictionary with ``errors`` (blocking issues), ``review`` (warnings),
        ``body`` metrics, ``evidence`` summary, ``teacher`` verification record,
        and basic document counts.
    """
    errors: list[str] = []
    warnings: list[str] = []
    docx_path = Path(path)
    if base_dir is None:
        base_dir = docx_path.resolve().parent

    _check_archive_security(docx_path, errors, warnings)

    if layout is not None and not layout.get('document_sha256'):
        errors.append('缺少文档摘要值，请重新生成分页记录')
    if layout is not None and d:
        if not layout.get('draft_sha256'):
            warnings.append('旧分页记录未绑定草稿，请重新预览以核对版本')
        elif layout['draft_sha256'] != draft_digest(d):
            errors.append('草稿或规则已改变，需要重新生成分页和预览记录')
    if layout and layout.get('document_sha256'):
        if hashlib.sha256(docx_path.read_bytes()).hexdigest() != layout['document_sha256']:
            errors.append('Word 文档已改变，需要重新生成分页和预览记录')

    doc = Document(docx_path)
    custom = bool(d and d.get('profile') == 'teacher')
    rules = teacher.resolve(d) if d else {}
    opts = rules if custom else (d or {})
    binding_info = {}
    if d is not None:
        try:
            d_resolved, metadata = resolve_draft_ir(d, base_dir=base_dir, appendix_numbering=opts.get('appendix_numbering', 'continuous'))
            binding_info = metadata['verified_bindings']
        except ValueError as exc:
            errors.append('语义引用或数据绑定解析失败: ' + str(exc))
            d_resolved = d
    else:
        d_resolved = None

    ident = doc.core_properties.identifier or ''
    content_status = doc.core_properties.content_status or ''
    is_our_doc = ident.startswith('course-design-paper:')
    allow_uncached_toc = False

    if is_our_doc and content_status == 'Draft':
        if not d or d.get('stage') == 'complete':
            errors.append('文档标记为草稿，须补证并重新生成，不能直接改配置定稿')
    elif is_our_doc and content_status == 'DraftNoPagination' and layout is None:
        allow_uncached_toc = True
        warnings.append('当前为 Tier 2 无 LibreOffice 分页模式：目录页码与页脚总页数尚未自动回填，请在 Microsoft Word / WPS 中更新整个目录并逐页复核')

    if ident == 'course-design-paper:teacher' and not custom:
        errors.append('本稿按当次教师要求生成，须提供原 --draft 才可按该标准核验')
        profile = None

    if doc.core_properties.author or doc.core_properties.last_modified_by:
        warnings.append('作者或最后编辑者元数据非空')

    for i, section in enumerate(doc.sections, 1):
        if any(v is None or abs(v.cm - x) > 0.03 for v, x in ((section.page_width, 21), (section.page_height, 29.7))):
            errors.append(f'第{i}节不是纵向 A4')
        if d:
            expected_margins = opts.get('margins', MARGINS.get(d['profile'], [3, 2.5, 3, 2]))
            actual_margins = (section.top_margin, section.bottom_margin, section.left_margin, section.right_margin)
            if any(v is None or abs(v.cm - x) > 0.03 for v, x in zip(actual_margins, expected_margins)):
                errors.append(f'第{i}节页边距')

    all_text = ''.join(el.text or '' for el in doc._element.iter(qn('w:t')))
    if PLACEHOLDER_PATTERN.search(all_text):
        errors.append('发现示例或待补内容')

    fonts = sorted({attr(el, 'eastAsia') for el in doc._element.iter(qn('w:rFonts')) if attr(el, 'eastAsia')})
    heads = [p.text for p in doc.paragraphs if p.style.name.startswith('Heading')]
    for p in doc.paragraphs:
        if p.style.name.startswith('Heading') and re.search(r'[。；：，、？！.,:;]$', p.text.strip()):
            warnings.append('标题末尾标点 ' + p.text)

    if not d and not profile and 'ReportBody' in doc.styles and is_our_doc:
        ident_profile = ident.split(':', 1)[1]
        if ident_profile in NAMES and ident_profile != 'teacher':
            profile = ident_profile
    if not d and not profile and 'ReportBody' in doc.styles and ident != 'course-design-paper:teacher':
        cover_text = ''.join(p.text for p in doc.paragraphs[:3])
        if doc.tables:
            cover_text += ''.join(c.text for c in doc.tables[0].rows[0].cells)
        profile = next((k for k, v in NAMES.items() if v and v in cover_text), 'generic')

    body: dict[str, Any] | None = None
    body_tables: int | None = None
    record: dict[str, Any] | None = None
    proof: dict[str, Any] | None = None

    if d or profile:
        mode = d['profile'] if d else str(profile)
        active_d = d_resolved if d_resolved is not None else d
        navigation(doc, mode, opts, layout, errors, warnings, d=active_d, allow_uncached_toc=allow_uncached_toc)
        if layout:
            errors.extend(layout.get('table_errors', []))
        exp_m = opts.get('margins', MARGINS.get(mode, [3, 2.5, 3, 2]))
        _check_layout_safeguards(doc, exp_m, is_our_doc, errors, warnings)
        if active_d or 'ReportBody' in doc.styles:
            body = body_metrics(doc, mode, active_d or {}, errors, warnings, rules)
            _, body_idx = teacher.layout_sections(active_d, opts)
            table_aligns = (
                [b.get('align') for b in (active_d['blocks'] + active_d.get('appendix', [])) if isinstance(b, dict) and 'table' in b]
                if active_d
                else None
            )
            app_num = opts.get('appendix_numbering', 'continuous')
            body_tables = check_tables(
                doc, mode, errors, body_idx, rules.get('table_style', 'three'),
                table_aligns, rules=rules, appendix_numbering=app_num,
            )

    if d_resolved:
        d_orig = d
        d = d_resolved
        mode = d['profile']
        paragraphs = doc.paragraphs
        first_block = next((b for b in d['blocks'] if not (isinstance(b, dict) and b.get('page'))), None)
        if not isinstance(first_block, dict) or 'h' not in first_block or int(first_block.get('level', 1)) != 1:
            errors.append('主章须从一级标题开始，前置内容请单独处理')

        native.validate(doc, d, errors, warnings)
        omml_total = len(doc._element.xpath('.//m:oMath'))
        if is_our_doc and omml_total > 0:
            preserved = native.extract_formula_sources(docx_path)
            if len(preserved) != omml_total:
                warnings.append(f'公式原始源码保留数量({len(preserved)})与文档 OMML 公式数({omml_total})不一致')
        proof = evidence.validate(d, doc, errors, warnings, base_dir=base_dir, verified_bindings=binding_info)
        if layout and 'source_hashes' in layout:
            current_hashes = {k: v['sha256'] for k, v in proof['verified_local'].items()}
            if layout['source_hashes'] != current_hashes:
                errors.append('引用原件与预览时版本不一致，请重新核读并渲染')
        if layout and 'binding_hashes' in layout:
            cur_bind = {k: v['sha256'] for k, v in proof.get('verified_bindings', {}).items()}
            if layout['binding_hashes'] != cur_bind:
                errors.append('数据绑定原文件与预览时版本不一致，请重新渲染')

        if d.get('document_type') and rules.get('cover', True):
            valid_types = {d['document_type'], '《' + d.get('meta', {}).get('course', '') + '》' + d['document_type']}
            if not any(p.text in valid_types for p in paragraphs[:4]):
                errors.append('封面文种与草稿不符')
        if d.get('stage') in ('plan', 'draft'):
            errors.append('规划或初稿阶段，须补证并审阅后再定稿')

        body_para_count = 0
        for i, p in enumerate(paragraphs):
            pf = p.paragraph_format
            if custom:
                role = {'ReportBody': 'body', 'Heading 1': 'h1', 'Heading 2': 'h2', 'Heading 3': 'h3'}.get(p.style.name)
                if role:
                    if role == 'body':
                        body_para_count += 1
                    teacher.format_or_check(p, teacher.style(rules, role), errors, f'段{i+1}')
                continue

            if p.style.name in ('Heading 1', 'Heading 2', 'Heading 3'):
                level = int(p.style.name[-1])
                size = 12 if mode == 'cloud' or (level > 1 and mode != 'program') else 14
                cn_font = '黑体' if mode == 'data' else '宋体'
                if p.alignment != 0 or pf.line_spacing != (1 if mode == 'program' else 1.5):
                    errors.append(f'段{i+1}标题对齐或行距')
                if mode == 'data':
                    gap = p._p.xpath('./w:pPr/w:spacing')
                    if not gap or any(attr(gap[0], k + 'Lines') != '50' for k in ('before', 'after')):
                        errors.append(f'段{i+1}数据结构标题段前后各半行')
                elif mode in ('image', 'program'):
                    before, after = (6, 6) if mode == 'program' else [(12, 6), (6, 0), (3, 0)][level - 1]
                    if (pf.space_before, pf.space_after) != (Pt(before), Pt(after)):
                        errors.append(f'段{i+1}标题间距')
                for r in p.runs:
                    if r.text:
                        r_cn = attr(r._r.find(qn('w:rPr') + '/' + qn('w:rFonts')), 'eastAsia')
                        if r.font.size != Pt(size) or not r.bold or r_cn != cn_font:
                            errors.append(f'段{i+1}标题字体、字号或加粗')

            if p.style.name != 'ReportBody':
                continue
            if p.alignment != 3 or pf.space_before != Pt(0) or pf.space_after != Pt(0):
                errors.append(f'段{i+1}正文应两端对齐且段前后为0')
            body_para_count += 1
            sp = p._p.find(qn('w:pPr') + '/' + qn('w:spacing'))
            if attr(sp, 'line') != ('480' if mode == 'program' else '360') or attr(sp, 'lineRule') != ('exact' if mode == 'program' else 'auto'):
                errors.append(f'段{i+1}行距')
            if attr(p._p.find(qn('w:pPr') + '/' + qn('w:ind')), 'firstLine') != '480':
                errors.append(f'段{i+1}首行缩进')
            for r in p.runs:
                if not r.text.strip():
                    continue
                r_cn = attr(r._r.find(qn('w:rPr') + '/' + qn('w:rFonts')), 'eastAsia')
                if r.font.name != 'Times New Roman' or r_cn != '宋体' or not r.font.size or r.font.size.pt != 12 or r.bold:
                    errors.append(f'段{i+1}正文字体字号或加粗')

        if not body_para_count:
            errors.append('未识别到正文样式')

        _check_exhibits_and_equations(doc, d, opts, rules, custom, body_tables, errors, warnings)

        main_blocks = [b for b in d['blocks'] if isinstance(b, dict)]
        figures = [b['figure'] for b in main_blocks if 'figure' in b]
        if mode not in ('generic', 'teacher') and not figures:
            errors.append('缺少正文设计图，请按课程要求核查')
        if mode in ('program', 'image') and len(figures) < 3:
            warnings.append('分别核对架构图、关键流程与真实界面图')
        if mode == 'cloud':
            if not any(b.get('code', '').strip() for b in main_blocks):
                errors.append('缺少主要源程序及注释')
            if not any('调用' in title for title in figures):
                warnings.append('核对函数调用关系图')
        if mode == 'data' and not d.get('appendix'):
            warnings.append('核对附录及源码提交要求')

        refs = d.get('references', [])
        if len({re.sub(r'\s+', '', x).lower() for x in refs}) != len(refs):
            errors.append('重复参考文献')
        from cite import check_gbt7714
        for idx_r, r_text in enumerate(refs, 1):
            fi, fw = check_gbt7714(r_text)
            for msg in fi + fw:
                warnings.append(f'文献[{idx_r}] {msg}')

        if custom:
            _, body_sec_idx = teacher.layout_sections(d, opts)
            sect_breaks = [i for i, p in enumerate(paragraphs) if p._p.xpath('./w:pPr/w:sectPr')]
            split = sect_breaks[body_sec_idx - 1] if 0 < body_sec_idx <= len(sect_breaks) else -1
            if split + 1 >= len(paragraphs):
                errors.append('缺少标题或正文')
                split = -1
            if rules.get('body_title', True) and split + 1 < len(paragraphs):
                title_p = paragraphs[split + 1]
                if title_p.text != d['title'].strip():
                    errors.append('正文题名不符')
                teacher.format_or_check(title_p, teacher.style(rules, 'title'), errors, '题名')

            all_p_texts = [p.text for p in paragraphs]
            abs_raw = d.get('abstract', '')
            abs_text_joined = ''.join(abs_raw) if isinstance(abs_raw, list) else str(abs_raw)
            abs_en_raw = d.get('abstract_en', '')
            abs_en_joined = ' '.join(abs_en_raw) if isinstance(abs_en_raw, list) else str(abs_en_raw)
            foreign_cnt = sum(
                1 for x in refs
                if re.search(r'[A-Za-z]{4,}', x.split('[')[0]) and not re.search(r'[\u4e00-\u9fff]', x.split('[')[0])
            )
            first_break = sect_breaks[0] if sect_breaks else -1
            measured = dict(
                words=(body or {}).get('units', 0),
                chapters=[c['title'] for c in (body or {}).get('chapters', [])],
                abstract=any(_compact(p.text) in ('摘要', '内容摘要') for p in paragraphs),
                abstract_words=len(_compact(abs_text_joined)),
                abstract_en_words=len(abs_en_joined.split()),
                keywords=len(d.get('keywords', [])),
                appendix=bool(d.get('appendix')),
                figures=sum('figure' in b for b in main_blocks),
                tables=sum('table' in b for b in main_blocks),
                references=len(refs),
                foreign_references=foreign_cnt,
                title_chars=len(_compact(d['title'])),
                footnotes=len(doc._element.xpath('.//w:footnoteReference')),
                cover=bool(
                    first_break >= 0
                    and any(t.tag == qn('w:tbl') for t in paragraphs[first_break]._p.itersiblings(preceding=True))
                ),
                toc=any(_compact(p.text) == '目录' for p in paragraphs),
                body_pages=(layout or {}).get('body_pages'),
                physical_pages=(layout or {}).get('physical_pages'),
            )
            items_all = d['blocks'] + d.get('appendix', [])
            if len(doc.inline_shapes) != sum(isinstance(b, dict) and 'figure' in b for b in items_all):
                errors.append('实际插图数与草稿不符')
            kw_layout = rules.get('keywords_layout', 'inline')
            if d.get('keywords'):
                expected_kw = '；'.join(d['keywords']) if kw_layout == 'block' else '关键词：' + '；'.join(d['keywords'])
                if expected_kw not in all_p_texts:
                    errors.append('关键词缺失或与草稿不符')
            if d.get('abstract'):
                abs_segs = [
                    s.strip()
                    for s in (d['abstract'] if isinstance(d['abstract'], list) else re.split(r'\n\s*\n', d['abstract']))
                    if s.strip()
                ]
                if any(s not in all_p_texts for s in abs_segs):
                    errors.append('摘要与草稿不符')
            author_year = d.get('citation_style') == 'author-year'
            if any((r if author_year else f'[{i}] ' + r) not in all_p_texts for i, r in enumerate(refs, 1)):
                errors.append('文献表与草稿不符')
            record = teacher.verify(d, rules, doc, errors, warnings, measured)

        if mode in ('program', 'data') and len(refs) < 5:
            errors.append('参考文献少于5篇')
        if mode == 'image' and not refs:
            errors.append('缺少真实引用及参考文献')
        if mode == 'image':
            if not 300 <= len(_compact(d.get('abstract', ''))) <= 500:
                errors.append('核对摘要300～500字')
            if not 3 <= len(d.get('keywords', [])) <= 5:
                errors.append('关键词数量应为3～5个')
            joined_heads = ''.join(heads).replace(' ', '').replace('　', '')
            for req_app in ('附录A', '附录B'):
                if req_app not in joined_heads:
                    errors.append('缺少' + req_app)

        if rules.get('cover', True) and not d.get('meta', {}).get('name'):
            warnings.append('个人资料留白')
        if mode == 'cloud':
            required_cloud = ['课程设计目的', '概要设计', '详细设计', '调试分析', '测试结果', '程序使用说明', '总结与体会', '程序代码及说明']
            for req_head in required_cloud:
                if not any(req_head in h for h in heads):
                    warnings.append('核对云计算章节 ' + req_head)
        if mode == 'image':
            if not d.get('abstract_en') or not d.get('keywords_en'):
                warnings.append('核对英文摘要与关键词')
            if d.get('meta', {}).get('category') not in ('A', 'B', 'C'):
                warnings.append('缺少图像课选题类别，请按题号核对专项任务')
            if re.search(r'\[\d|[图表式]\s*\d', d.get('abstract', '')):
                warnings.append('摘要中核查图表、公式或引用')
            if len(d.get('keywords_en', [])) != len(d.get('keywords', [])):
                warnings.append('中英文关键词数量不一致')
        if mode == 'program':
            warnings.append('按本次要求另核对作品验收表')

    uniq_errors = sorted(set(errors))
    uniq_warnings = sorted(set(warnings))
    return dict(
        evidence=proof,
        teacher=record,
        body=body,
        body_tables=body_tables,
        sections=len(doc.sections),
        headings=heads,
        tables=len(doc.tables),
        inline_objects=len(doc.inline_shapes),
        fonts=fonts,
        errors=uniq_errors,
        review=uniq_warnings,
        diagnostics=_build_diagnostics(uniq_errors, uniq_warnings),
    )


def main() -> None:
    """CLI entrypoint for standalone DOCX auditing."""
    parser = argparse.ArgumentParser(description='Read-only structural and evidence audit for generated DOCX files.')
    parser.add_argument('docx', type=Path)
    parser.add_argument('--draft', type=Path)
    parser.add_argument('--profile', choices=['cloud', 'data', 'program', 'image', 'generic'])
    parser.add_argument('--layout', type=Path)
    parser.add_argument('--summary', action='store_true', help='Only counts, chapter metrics and all issues')
    args = parser.parse_args()

    def _read_json(p: Path | None) -> dict[str, Any] | None:
        return json.loads(p.read_text('utf-8-sig')) if p else None

    result = check(
        args.docx,
        _read_json(args.draft),
        _read_json(args.layout),
        args.profile,
        base_dir=args.draft.resolve().parent if args.draft else None,
    )
    if args.summary:
        result = {k: result[k] for k in ('body', 'evidence', 'sections', 'tables', 'inline_objects', 'errors', 'review')}
    print(json.dumps(result, ensure_ascii=False, indent=None if args.summary else 2))
    raise SystemExit(int(bool(result['errors'])))


if __name__ == '__main__':
    main()

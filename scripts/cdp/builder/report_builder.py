"""Modular Word report builder (``Report``) producing pure, human-grade Word documents.

v2.0.0 upgrades:
- Zero tool fingerprints: uses native Word styles (``Normal``, ``Heading 1~3``, ``TOC 1~3``)
  without ``ReportBody``/``ReportCode`` custom styles or ``core_properties`` tool identifiers.
- Restrained ``keep_with_next`` policy and automatic cross-page table splitting (``>= 6`` rows).
- Decoupled table header vs body column alignment (``header_align`` + ``align``).
- Left-aligned references by default (preventing stretched URL whitespace rivers).
- Optional ``lead`` when the immediately preceding paragraph already cites the exhibit.
- Idempotent ``note`` prefix deduplication, customizable ``cover_fields``, and configurable ``code`` style.
"""
from __future__ import annotations

import json
import re
from datetime import datetime, timezone
from pathlib import Path

from docx import Document
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH as Align, WD_TAB_ALIGNMENT, WD_TAB_LEADER
from docx.oxml import OxmlElement as E
from docx.oxml.ns import qn
from docx.shared import Cm, Pt

import native
import teacher
from cdp.builder.images import safe_pic
from cdp.builder.xml_helpers import border, field, fmt, font, grid, outline, tag, text
from citation_tokens import NUMERIC, RICH_TOKEN, numbers, plain_rich, resolve_draft_ir

LONG_TABLE_THRESHOLD = 6
DEFAULT_MARGINS = [3, 2.5, 3, 2]
VALID_PROFILES = ('generic', 'teacher')
DEFAULT_COVER_FIELDS = [
    ('姓　　名', 'name'),
    ('学　　号', 'id'),
    ('专　　业', 'major'),
    ('班　　级', 'class'),
    ('指导教师', 'teacher'),
    ('职　　称', 'rank'),
]
ALIGN_MAP = {
    'left': Align.LEFT,
    'center': Align.CENTER,
    'right': Align.RIGHT,
    'justify': Align.JUSTIFY,
}
NOTE_PREFIX_RE = re.compile(r'^(?:注|图注|表注|Note)\s*[:：]', re.I)


def format_note_text(raw_note: str) -> str:
    """Prepend ``注：`` idempotently without duplicating an existing note/caption prefix."""
    cleaned = str(raw_note).strip()
    if NOTE_PREFIX_RE.match(cleaned):
        return cleaned
    return '注：' + cleaned


def _code_display_width(line: str) -> int:
    """Estimate monospace column width counting CJK/full-width chars as 2 columns."""
    w = 0
    for ch in line:
        w += 2 if ord(ch) > 0x2E7F else 1
    return w


def _normalize_cover_fields(raw_fields, meta: dict) -> list[tuple[str, str]]:
    """Normalize ``cover_fields`` definitions into ``[(label, display_value), ...]``."""
    if not raw_fields:
        return [(lbl, str(meta.get(key, ''))) for lbl, key in DEFAULT_COVER_FIELDS]
    out: list[tuple[str, str]] = []
    for item in raw_fields:
        if isinstance(item, (list, tuple)) and len(item) >= 2:
            label = str(item[0])
            key = str(item[1])
            default_val = str(item[2]) if len(item) >= 3 and item[2] is not None else ''
            val = str(meta.get(key, default_val)) if key else default_val
            out.append((label, val))
        elif isinstance(item, dict):
            label = str(item.get('label', ''))
            key = str(item.get('key', ''))
            if 'value' in item and item['value'] is not None:
                val = str(item['value'])
            elif key:
                val = str(meta.get(key, item.get('default', '')))
            else:
                val = ''
            out.append((label, val))
        else:
            raise ValueError('cover_fields 项须为 [label, key] 或 {label, key/value}')
    return out


class Report:
    """Compile a validated JSON draft into a pure, native-style editable ``.docx`` ``Document``."""

    def __init__(self, data, root):
        self.rules = teacher.resolve(data)
        self.base = Path(root).resolve()
        self.raw_d = data
        opts_pre = self.rules if data.get('profile') == 'teacher' else data
        data, self.ir_meta = resolve_draft_ir(
            data,
            self.base,
            appendix_numbering=opts_pre.get('appendix_numbering', 'continuous'),
        )
        self.d = data
        self.mode = data['profile']
        self.meta = data.get('meta', {})
        self.formula_records = []
        self.formula_warnings = []
        self.code_warnings = []
        self.layout_adjustments = []
        self.long_table_captions = set()
        self._last_body_text = ''
        self.title = data['title'].strip()
        if self.mode not in VALID_PROFILES:
            raise ValueError('公开版请使用 generic 或 teacher 配置')
        self.course = self.meta.get('course') or ''
        if 'document_type' in data and (
            self.mode not in ('generic', 'teacher')
            or not teacher.string(data['document_type'])
            or re.search(r'[\r\n\t]', data['document_type'])
        ):
            raise ValueError('document_type 仅用于通用封面，需提供单行文种名称')
        if not self.title:
            raise ValueError('Missing title')
        self.citation_style = data.get('citation_style', 'numeric')
        if self.citation_style not in ('numeric', 'author-year'):
            raise ValueError('citation_style 仅支持 numeric 或 author-year')

        self.doc = Document()
        self.break_next = False
        self.entries = []
        self.count = {'figure': 0, 'table': 0, 'equation': 0}
        self.app_count = {'figure': 0, 'table': 0, 'equation': 0}

        opts = self.rules if self.mode == 'teacher' else data
        self.opts = opts
        self.has_cover = opts.get('cover', True)
        self.front_pages = data.get('front_pages', [])
        if not isinstance(self.front_pages, list):
            raise ValueError('front_pages 需为对象数组')
        self.table_style = opts.get('table_style', 'three')
        self.toc = opts.get('toc', True)
        self.depth = int(opts.get('toc_depth', 3))
        if not 1 <= self.depth <= 3:
            raise ValueError('toc_depth must be 1–3')
        self.total = opts.get('show_total', False)
        self.abstract_layout = opts.get('abstract_layout', 'inline')
        self.abstract_page_num = opts.get('abstract_page_num', 'roman' if self.abstract_layout == 'separate' else 'none')
        self.toc_page_num = opts.get('toc_page_num', 'none')
        self.abstract_heading = opts.get('abstract_heading', '摘　要')
        self.abstract_en_heading = opts.get('abstract_en_heading', 'Abstract')
        self.keywords_layout = opts.get('keywords_layout', 'inline')
        self.appendix_numbering = opts.get('appendix_numbering', 'continuous')
        self.footnote_fmt = opts.get('footnote_fmt', 'decimal')
        self.footnote_restart = opts.get('footnote_restart', 'eachPage')
        self.body_title = opts.get('body_title', True)
        self.header_spec = teacher.normalize_header(opts['header']) if opts.get('header') else None
        self.in_appendix = False
        self.refs = data.get('references', [])
        self.cited = []
        self.margins = opts.get('margins', DEFAULT_MARGINS)
        self.width = 21 - sum(self.margins[2:])
        self.body_height = max(8.0, 29.7 - sum(self.margins[:2]))
        self.lines = 1.5

        # Pure human-grade core properties: zero tool identifier or version fingerprint
        self.doc.core_properties.identifier = ''
        self.doc.core_properties.version = ''
        if data.get('stage') != 'complete':
            self.doc.core_properties.content_status = 'Draft'
        self.college = self.meta.get('college', '')
        self.doc.core_properties.author = ''
        self.doc.core_properties.last_modified_by = ''
        self.doc.core_properties.comments = ''
        self.doc.core_properties.created = self.doc.core_properties.modified = datetime.now(timezone.utc)

        font(self.doc.styles['Normal'])
        self.doc.styles['Normal'].paragraph_format.space_after = Pt(0)
        self.doc.styles['Normal'].paragraph_format.widow_control = True

        for level in range(1, 4):
            name = 'TOC ' + str(level)
            sty = self.doc.styles[name] if name in self.doc.styles else self.doc.styles.add_style(name, 1)
            sty.element.attrib.pop(qn('w:customStyle'), None)
            sty.base_style = self.doc.styles['Normal']
            tst = teacher.style(self.rules, 'toc_l' + str(level))
            font(sty, tst['cn'], tst['pt'], tst['bold'], tst['latin'])
            pf = sty.paragraph_format
            pf.line_spacing = Pt(tst['exact']) if 'exact' in tst else tst['multiple']
            pf.left_indent = Pt((level - 1) * 18)
            pf.keep_together = True
            pf.widow_control = True
            pf.space_before = Pt(tst['before'])
            pf.space_after = Pt(tst['after'])
            pf.tab_stops.add_tab_stop(Cm(self.width - 0.12), WD_TAB_ALIGNMENT.RIGHT, WD_TAB_LEADER.DOTS)

        tag(self.doc.settings.element, 'updateFields', val='true')
        self.setup(self.doc.sections[0])

    def setup(self, s):
        s.page_width = Cm(21)
        s.page_height = Cm(29.7)
        s.top_margin, s.bottom_margin, s.left_margin, s.right_margin = map(Cm, self.margins)
        s.footer_distance = Cm(1.5)
        s.header_distance = Cm(1.5)
        for x in s._sectPr.findall(qn('w:docGrid')):
            s._sectPr.remove(x)

    def write_header(self, s):
        s.header.is_linked_to_previous = False
        p = s.header.paragraphs[0]
        p.clear()
        p.style = 'Normal'
        if not self.header_spec:
            return
        hs = self.header_spec
        fmt(p, align=ALIGN_MAP[hs['align']], line=1, before=0, after=0)
        text(p, hs['text'], hs['pt'], hs['cn'], hs['bold'], hs['latin'])
        if hs.get('border_bottom', True):
            pbdr = tag(p._p.get_or_add_pPr(), 'pBdr')
            tag(pbdr, 'bottom', val='single', sz='6', space='1', color='000000')

    def clear_header(self, s):
        s.header.is_linked_to_previous = False
        p = s.header.paragraphs[0]
        p.clear()

    def write_roman_footer(self, p, lower=False):
        p.clear()
        p.style = 'Normal'
        fmt(p)
        field(p, 'PAGE', 'i' if lower else 'I', page=True)
        for r in p.runs:
            font(r, '宋体', 9)
            r.font.name = '宋体'

    def configure_section(self, s, num_mode='none', with_header=False):
        s.footer.is_linked_to_previous = False
        for x in s._sectPr.findall(qn('w:pgNumType')):
            s._sectPr.remove(x)
        if num_mode == 'body':
            num = tag(s._sectPr, 'pgNumType', start=1, fmt='decimal')
            s._sectPr.insert_element_before(num, 'w:cols', 'w:docGrid')
            self.write_footer(s.footer.paragraphs[0])
        elif num_mode in ('roman_restart', 'lower_roman_restart'):
            lower = num_mode.startswith('lower_')
            num = tag(s._sectPr, 'pgNumType', start=1, fmt='lowerRoman' if lower else 'upperRoman')
            s._sectPr.insert_element_before(num, 'w:cols', 'w:docGrid')
            self.write_roman_footer(s.footer.paragraphs[0], lower=lower)
        elif num_mode in ('roman_continue', 'lower_roman_continue'):
            lower = num_mode.startswith('lower_')
            num = tag(s._sectPr, 'pgNumType', fmt='lowerRoman' if lower else 'upperRoman')
            s._sectPr.insert_element_before(num, 'w:cols', 'w:docGrid')
            self.write_roman_footer(s.footer.paragraphs[0], lower=lower)
        else:
            s.footer.paragraphs[0].clear()
        if with_header and self.header_spec:
            self.write_header(s)
        else:
            self.clear_header(s)

    def section(self, body, num_mode=None, with_header=None):
        s = self.doc.add_section()
        self.setup(s)
        prev = self.doc.paragraphs[-1]
        if not prev.text and prev._p.pPr is not None:
            fmt(prev, line=Pt(1))
        mode = num_mode if num_mode is not None else ('body' if body else 'none')
        hdr = (
            with_header
            if with_header is not None
            else (mode == 'body' or (self.header_spec and self.header_spec.get('scope') == 'all_numbered' and mode != 'none'))
        )
        self.configure_section(s, mode, hdr)
        return s

    def write_footer(self, p):
        p.clear()
        p.style = 'Normal'
        fmt(p)
        if self.total:
            text(p, '第 ', 9)
        field(p, 'PAGE', '1', page=True)
        if self.total:
            text(p, ' 页　共 ', 9)
            field(p, 'SECTIONPAGES', str(self.d.get('body_pages', '')), page=True)
            text(p, ' 页', 9)
        for r in p.runs:
            font(r, '宋体', 9)
            r.font.name = '宋体'

    def para(self, s='', sz=12, cn='宋体', bold=False, style=None, **kw):
        p = fmt(self.doc.add_paragraph(style=style), **kw)
        if self.break_next:
            p.paragraph_format.page_break_before = True
            self.break_next = False
        if s:
            text(p, s, sz, cn, bold)
        return p

    def cover(self):
        m = self.meta
        self.para(m.get('school', ''), 24, '黑体', True, before=14, after=18)
        p = self.para(after=10)
        if self.course:
            text(p, '《' + self.course + '》', 20, '黑体', True)
            if len(self.course) > 9:
                p = self.para(after=10)
        text(p, self.d.get('document_type', '课程设计报告'), 26, '宋体', True)
        p = self.para('题　目　', 18, '宋体', True, before=12, after=15)
        text(p, self.title, 18, '宋体', True).underline = True

        raw_fields = self.d.get('cover_fields') or self.opts.get('cover_fields')
        pairs = _normalize_cover_fields(raw_fields, m)
        t = grid(self.doc, [4.2, 8.1], len(pairs))
        outline(t, 0)
        for row, (label, val) in zip(t.rows, pairs):
            row.height = Pt(32)
            for x, c in enumerate(row.cells):
                c.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
                if x:
                    border(tag(c._tc.get_or_add_tcPr(), 'tcBorders'), 'bottom', 8)
                p = fmt(c.paragraphs[0], Align.CENTER if x else Align.RIGHT)
                lbl_text = label if (not label or label.endswith(('：', ':'))) else label + '：'
                text(p, val if x else lbl_text, 18, '宋体', True)
        self.para(self.college, 22, '宋体', True, before=34, after=12)
        self.para(m.get('date', '　　 年　　月'), 18, '宋体', True)

    def rich(self, p, s, ref=None, sz=12, cn='宋体', bold=False, latin='Times New Roman'):
        split_pat = '(' + NUMERIC.pattern + '|' + RICH_TOKEN.pattern + ')'
        for part in re.split(split_pat, s):
            if not part:
                continue
            if part == '{ref}' and ref:
                if isinstance(ref, tuple):
                    prefix, num_str, seq_kind = ref
                    text(p, prefix, sz, cn, bold, latin)
                    native.link(p, seq_kind, num_str, False, sz, cn, bold)
                else:
                    text(p, ref[0], sz, cn, bold, latin)
                    native.link(p, 'Figure' if ref[0] == '图' else 'Table', ref[1:], False, sz, cn, bold)
            elif re.fullmatch(r'\{(fn|fig|tab|eq|app_fig|app_tab|app_eq):\d+\}', part):
                k, num = part[1:-1].split(':')
                if k == 'fn':
                    native.footnote(self, p, int(num))
                    continue
                if k in ('fig', 'tab', 'eq'):
                    text(p, {'fig': '图', 'tab': '表', 'eq': '式('}[k], sz, cn, bold, latin)
                    native.link(p, {'fig': 'Figure', 'tab': 'Table', 'eq': 'Equation'}[k], num, False, sz, cn, bold)
                    if k == 'eq':
                        text(p, ')', sz, cn, bold, latin)
                else:
                    alpha = self.appendix_numbering == 'alpha'
                    pre = {
                        'app_fig': '图A-' if alpha else '附图',
                        'app_tab': '表A-' if alpha else '附表',
                        'app_eq': '式(A-' if alpha else '附式(',
                    }[k]
                    sk = {'app_fig': 'AppendixFigure', 'app_tab': 'AppendixTable', 'app_eq': 'AppendixEquation'}[k]
                    text(p, pre, sz, cn, bold, latin)
                    native.link(p, sk, num, False, sz, cn, bold)
                    if k == 'app_eq':
                        text(p, ')', sz, cn, bold, latin)
            elif part.startswith('{math:') and part.endswith('}'):
                native.inline_math(p, part[6:-1], strict=True, recorder=self.formula_records)
            elif re.fullmatch(r'\{(sup|sub|it):[^{}]+\}', part):
                k, val = part[1:-1].split(':', 1)
                r = text(p, val, sz, cn, bold, latin)
                if k == 'sup':
                    r.font.superscript = True
                elif k == 'sub':
                    r.font.subscript = True
                elif k == 'it':
                    r.italic = True
            elif self.citation_style == 'numeric' and NUMERIC.fullmatch(part):
                flat_nums = numbers(part, len(self.refs))
                if not flat_nums:
                    text(p, part, sz, cn, bold, latin)
                    continue
                if not self.refs or any(not 1 <= a <= len(self.refs) for a in flat_nums):
                    raise ValueError('Bad citation ' + part)
                for a in flat_nums:
                    if a not in self.cited:
                        self.cited.append(a)
                for tok in re.split(r'(\d+)', part):
                    if tok.isdigit():
                        native.link(p, 'Source', tok, True, sz, cn, bold)
                    elif tok:
                        text(p, tok, sz, cn, bold, latin).font.superscript = True
            else:
                text(p, part, sz, cn, bold, latin)

    def body(self, s, keep=False, ref=None):
        p = self.para(line=self.lines, align=Align.JUSTIFY, keep=keep, style='Normal')
        p.paragraph_format.first_line_indent = Pt(24)
        self.rich(p, s, ref)
        if self.mode == 'teacher':
            teacher.format_or_check(p, teacher.style(self.rules, 'body'))
        ref_str = (ref[0] + ref[1]) if isinstance(ref, tuple) else ref
        self._last_body_text = plain_rich(s, ref=ref_str, short=False, appendix_numbering=self.appendix_numbering)
        return p

    def heading(self, s, level=1):
        size = 12 if level > 1 else 14
        a, b = [(12, 6), (6, 0), (3, 0)][level - 1]
        p = self.para(
            s, size, '宋体', True,
            style='Heading ' + str(level),
            align=Align.LEFT,
            line=1.5,
            before=a,
            after=b,
            keep=True,
            keep_together=True,
        )
        if self.mode == 'teacher':
            teacher.format_or_check(p, teacher.style(self.rules, 'h' + str(level)))
        self.bookmark(p, s, level)
        self._last_body_text = ''
        return p

    def bookmark(self, p, s, level):
        n = len(self.entries) + 1
        start = tag(p._p, 'bookmarkStart', id=n, name='chap' + str(n))
        p._p.insert(1, start)
        tag(p._p, 'bookmarkEnd', id=n)
        self.entries.append((n, s, level))

    def _write_code_block(self, e: dict) -> None:
        if e.get('caption'):
            self.para(e['caption'], 10.5, '宋体', True, align=Align.LEFT, before=3, after=3, keep=True)
        code_st = teacher.style(self.rules, 'code')
        line_spacing = Pt(code_st['exact']) if 'exact' in code_st else code_st['multiple']
        bg = (code_st.get('bg_color') or '').lstrip('#').upper()
        bdr_color = (code_st.get('border_color') or '').lstrip('#').upper()
        max_chars = int(code_st.get('max_line_chars') or 82)
        lines = e['code'].splitlines() or ['']
        for j, line in enumerate(lines):
            p = self.para(
                style='Normal',
                align=ALIGN_MAP[code_st['align']],
                line=line_spacing,
                before=code_st['before'] + (3 if j == 0 else 0),
                after=code_st['after'] + (3 if j == len(lines) - 1 else 0),
                keep=j == 0 and len(lines) > 1,
            )
            p.paragraph_format.left_indent = Pt(code_st.get('indent', 0) or 6)
            p.paragraph_format.right_indent = Pt(6)
            ppr = p._p.get_or_add_pPr()
            if bg:
                shd = E('w:shd')
                shd.set(qn('w:val'), 'clear')
                shd.set(qn('w:color'), 'auto')
                shd.set(qn('w:fill'), bg)
                ppr.append(shd)
            if bdr_color:
                pbdr = tag(ppr, 'pBdr')
                for side in ('left', 'right'):
                    tag(pbdr, side, val='single', sz='4', space='4', color=bdr_color)
                if j == 0:
                    tag(pbdr, 'top', val='single', sz='4', space='4', color=bdr_color)
                if j == len(lines) - 1:
                    tag(pbdr, 'bottom', val='single', sz='4', space='4', color=bdr_color)
            if line:
                text(p, line, code_st['pt'], code_st['cn'], code_st['bold'], code_st['latin'])
            disp_w = _code_display_width(line)
            if disp_w > max_chars:
                msg = f'代码块第 {j + 1} 行宽度约 {disp_w} 列，超过建议上限 {max_chars} 列，可能自动折行影响可读性'
                self.code_warnings.append(msg)
                self.layout_adjustments.append(dict(
                    kind='code_line_too_wide',
                    line=j + 1,
                    display_width=disp_w,
                    max_line_chars=max_chars,
                    message=msg,
                ))
        self._last_body_text = ''

    def exhibit(self, e, kind):
        in_app = self.in_appendix and self.appendix_numbering != 'continuous'
        if in_app:
            self.app_count[kind] += 1
            num = self.app_count[kind]
            seq_kind = 'Appendix' + kind.title()
            if self.appendix_numbering == 'alpha':
                prefix = '图A-' if kind == 'figure' else '表A-'
            else:
                prefix = '附图' if kind == 'figure' else '附表'
        else:
            self.count[kind] += 1
            num = self.count[kind]
            seq_kind = kind.title()
            prefix = '图' if kind == 'figure' else '表'
        ref_str = prefix + str(num)
        ref_spec = (prefix, str(num), seq_kind)

        if not str(e.get('analysis', '')).strip():
            raise ValueError('Missing exhibit context')

        lead_raw = str(e.get('lead') or '')
        if lead_raw.strip():
            if '{ref}' not in lead_raw and not re.search(re.escape(ref_str) + r'(?!\d)', lead_raw):
                raise ValueError('Missing exhibit context')
            # Restrained keep_with_next: do NOT force keep_with_next on lead prose paragraph
            self.body(lead_raw, False, ref_spec)
        else:
            # Smart optional lead: valid when the immediately preceding body paragraph already cites this exhibit
            if not self._last_body_text or not re.search(re.escape(ref_str) + r'(?!\d)', self._last_body_text):
                raise ValueError('Missing exhibit context')

        if kind == 'figure':
            path = (self.base / e['file']).resolve()
            if not path.is_relative_to(self.base):
                raise ValueError('Keep figures inside the draft folder')
            pic, ratio = safe_pic(path)
            req_w = float(e.get('width', 14.5))
            max_h = float(e.get('max_height', min(15.0, max(6.0, self.body_height - 4.5))))
            w = min(self.width, req_w, max_h / ratio)
            if w < req_w - 0.05:
                self.layout_adjustments.append(dict(
                    kind='figure_auto_scale',
                    ref=ref_str,
                    requested_cm=round(req_w, 2),
                    applied_cm=round(w, 2),
                    body_width_cm=round(self.width, 2),
                    max_height_cm=round(max_h, 2),
                ))
            p = self.para(keep=True, keep_together=True)
            shape = p.add_run().add_picture(pic, width=Cm(w))
            shape._inline.docPr.set('descr', e[kind])

        cap = self.para(before=3, after=3, keep=kind == 'table' or bool(e.get('note')), keep_together=True)
        text(cap, prefix, 10.5)
        native.seq(cap, seq_kind, num, 10.5)
        self.rich(cap, '　' + e[kind], sz=10.5)
        if e.get('footnote'):
            native.footnote(self, cap, int(e['footnote']))
        if self.mode == 'teacher':
            st = teacher.style(self.rules, 'caption')
            teacher.format_or_check(cap, st)

        if kind == 'table':
            rows = e.get('rows')
            if not isinstance(rows, list) or len(rows) < 2 or not isinstance(rows[0], list) or not rows[0]:
                raise ValueError('Invalid table')
            n = len(rows[0])
            weights = e.get('widths', [1] * n)
            if len(weights) != n or min(weights) <= 0 or any(not isinstance(row, list) or len(row) != n for row in rows):
                raise ValueError('Invalid table')
            allow_split = e.get('allow_split')
            if allow_split is None:
                allow_split = bool(e.get('long_table')) or len(rows) >= LONG_TABLE_THRESHOLD
            if allow_split:
                self.long_table_captions.add(ref_str + e[kind])
                self.layout_adjustments.append(dict(
                    kind='long_table_auto_split',
                    ref=ref_str,
                    rows=len(rows),
                    repeated_header=True,
                ))
            t = grid(self.doc, [self.width * w / sum(weights) for w in weights], len(rows))
            prop = t._tbl.tblPr
            look = prop.find(qn('w:tblLook'))
            if look is None:
                look = tag(prop, 'tblLook')
            for key in ('firstRow', 'lastRow', 'firstColumn', 'lastColumn', 'noHBand', 'noVBand', 'val'):
                look.set(qn('w:' + key), '0600' if key == 'val' else '1' if key.startswith('no') else '0')
            borders = tag(prop, 'tblBorders')
            prop.insert_element_before(borders, 'w:tblLayout', 'w:tblLook')
            for side in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV'):
                weight = 12 if side in ('top', 'bottom') else 0
                if self.table_style != 'three':
                    weight = 4 if self.table_style == 'grid' else 0
                border(borders, side, weight)
            tag(t.rows[0]._tr.get_or_add_trPr(), 'tblHeader')

            col_aligns = e.get('align')
            if col_aligns is not None:
                if not isinstance(col_aligns, list) or len(col_aligns) != n or any(a not in ('left', 'center', 'right') for a in col_aligns):
                    raise ValueError('表格 align 须为与列数等长的 left/center/right 数组')
            header_aligns = e.get('header_align')
            if header_aligns is not None:
                if not isinstance(header_aligns, list) or len(header_aligns) != n or any(a not in ('left', 'center', 'right') for a in header_aligns):
                    raise ValueError('表格 header_align 须为与列数等长的 left/center/right 数组')

            th_st = teacher.style(self.rules, 'table_header')
            tc_st = teacher.style(self.rules, 'table_cell')
            for y, (r, values) in enumerate(zip(t.rows, rows)):
                row_st = th_st if y == 0 else tc_st
                row_line = Pt(row_st['exact']) if 'exact' in row_st else row_st['multiple']
                if allow_split:
                    # Keep header row bound to row 1 (never orphan header); allow interior rows to split cleanly
                    row_keep = (y == 0) or (y == len(rows) - 1 and bool(e.get('note')))
                else:
                    row_keep = y < len(rows) - 1 or bool(e.get('note'))
                for col_idx, (c, val) in enumerate(zip(r.cells, values)):
                    edges = tag(c._tc.get_or_add_tcPr(), 'tcBorders')
                    if self.table_style == 'three':
                        border(edges, 'top', 12 if y == 0 else 6 if y == 1 else 0)
                        border(edges, 'left', 0)
                        border(edges, 'bottom', 6 if y == 0 else 12 if y == len(rows) - 1 else 0)
                        border(edges, 'right insideH insideV tl2br tr2bl', 0)
                    else:
                        border(edges, 'top left bottom right', 4 if self.table_style == 'grid' else 0)
                        border(edges, 'tl2br tr2bl', 0)
                    c.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.TOP
                    if y == 0:
                        al = ALIGN_MAP[header_aligns[col_idx]] if header_aligns else ALIGN_MAP[th_st['align']]
                    else:
                        al = ALIGN_MAP[col_aligns[col_idx]] if col_aligns else ALIGN_MAP[tc_st['align']]
                    p = fmt(c.paragraphs[0], al, line=row_line, before=row_st['before'], after=row_st['after'], keep=row_keep)
                    self.rich(p, str(val), sz=row_st['pt'], cn=row_st['cn'], bold=row_st['bold'], latin=row_st['latin'])

        if e.get('note'):
            nt_st = teacher.style(self.rules, 'table_note')
            nt_line = Pt(nt_st['exact']) if 'exact' in nt_st else nt_st['multiple']
            note = self.para(align=ALIGN_MAP[nt_st['align']], line=nt_line, before=nt_st['before'], after=nt_st['after'])
            note.paragraph_format.first_line_indent = Pt(nt_st['indent'])
            self.rich(note, format_note_text(e['note']), sz=nt_st['pt'], cn=nt_st['cn'], bold=nt_st['bold'], latin=nt_st['latin'])
        self.body(e['analysis'], ref=ref_spec)

    def block(self, e):
        if isinstance(e, str):
            self.body(e)
        elif 'h' in e:
            level = int(e.get('level', 1))
            if not 1 <= level <= 3:
                raise ValueError('Invalid heading level')
            self.heading(e['h'], level)
        elif 'figure' in e:
            self.exhibit(e, 'figure')
        elif 'table' in e:
            self.exhibit(e, 'table')
        elif 'list' in e:
            items = e['list']
            if not isinstance(items, list) or not items or not all(isinstance(x, str) and x.strip() for x in items):
                raise ValueError('list 须为非空字符串数组')
            ordered = e.get('ordered', True)
            for j, item in enumerate(items, 1):
                prefix = f'（{j}）' if ordered else '• '
                self.body(prefix + item)
        elif 'code' in e:
            self._write_code_block(e)
        elif 'equation' in e or 'math' in e or 'latex' in e:
            in_app = self.in_appendix and self.appendix_numbering != 'continuous'
            if in_app:
                self.app_count['equation'] += 1
                eq_num = self.app_count['equation']
                eq_kind = 'AppendixEquation'
                eq_pre = '\t(A-' if self.appendix_numbering == 'alpha' else '\t(附'
            else:
                self.count['equation'] += 1
                eq_num = self.count['equation']
                eq_kind = 'Equation'
                eq_pre = '\t('
            p = self.para(align=Align.LEFT, line=1.5, keep_together=True)
            p.paragraph_format.tab_stops.add_tab_stop(Cm(self.width / 2), WD_TAB_ALIGNMENT.CENTER)
            p.paragraph_format.tab_stops.add_tab_stop(Cm(self.width), WD_TAB_ALIGNMENT.RIGHT)
            p.add_run('\t')
            om = E('m:oMath')
            p._p.append(om)
            bm_name = 'cdp' + eq_kind + str(eq_num)
            if 'latex' in e:
                vchk = native.validate_latex(e['latex'], body_width_cm=self.width, display=True)
                if not vchk['ok']:
                    err = vchk['error']
                    hint = f"（{err['fix_hint']}）" if err.get('fix_hint') else ''
                    raise native.FormulaError(
                        f"公式({eq_num})转换失败：{err['message']}{hint}",
                        code=err['code'],
                        tex=e['latex'],
                        position=err.get('position'),
                        fix_hint=err.get('fix_hint', ''),
                    )
                self.formula_warnings.extend(vchk['warnings'])
                native.latex_to_omml(om, e['latex'], strict=True)
                self.formula_records.append(dict(
                    kind='display', format='latex', number=eq_num, label=e.get('label'), bookmark=bm_name, source=e['latex'],
                ))
            elif 'math' in e:
                native.math(om, e['math'])
                self.formula_records.append(dict(
                    kind='display', format='math_ast', number=eq_num, label=e.get('label'), bookmark=bm_name,
                    source=json.dumps(e['math'], ensure_ascii=False),
                ))
            else:
                for token in e.get('equation', []):
                    r = E('m:r')
                    om.append(r)
                    pr = E('m:rPr')
                    r.append(pr)
                    st = E('m:sty')
                    st.set(qn('m:val'), token[1])
                    pr.append(st)
                    t = E('m:t')
                    t.text = token[0]
                    r.append(t)
                self.formula_records.append(dict(
                    kind='display', format='equation_tokens', number=eq_num, label=e.get('label'), bookmark=bm_name,
                    source=json.dumps(e.get('equation', []), ensure_ascii=False),
                ))
            text(p, eq_pre)
            native.seq(p, eq_kind, eq_num)
            text(p, ')')
            self._last_body_text = ''
        elif e.get('page'):
            self.break_next = True
        else:
            raise ValueError('Unknown content block')

    def toc_title(self, p, page_break=True):
        st = teacher.style(self.rules, 'toc_title')
        line = Pt(st['exact']) if 'exact' in st else st['multiple']
        fmt(p, align=ALIGN_MAP[st['align']], line=line, before=st['before'], after=st['after'], keep=True)
        p.paragraph_format.first_line_indent = Pt(st['indent'])
        p.paragraph_format.page_break_before = page_break
        text(p, '目　录', st['pt'], st['cn'], st['bold'], st['latin'])
        return p

    def fill_toc(self, marker):
        items = [v for v in self.entries if v[2] <= self.depth]
        if not items:
            raise ValueError('No TOC entries')
        for k, (n, s, lvl) in enumerate(items):
            p = marker.insert_paragraph_before(style='TOC ' + str(lvl))
            st = teacher.style(self.rules, 'toc_l' + str(lvl))
            line = Pt(st['exact']) if 'exact' in st else st['multiple']
            fmt(p, Align.LEFT, line=line, before=st['before'], after=st['after'])
            pf = p.paragraph_format
            pf.left_indent = Pt((lvl - 1) * 18)
            pf.keep_together = True
            if lvl == 1 and k + 1 < len(items) and items[k + 1][2] > 1:
                pf.keep_with_next = True
            if k == 0:
                tag(p.add_run()._r, 'fldChar', fldCharType='begin')
                instr = tag(p.add_run()._r, 'instrText')
                instr.set(qn('xml:space'), 'preserve')
                instr.text = f' TOC \\o "1-{self.depth}" \\h \\u '
                tag(p.add_run()._r, 'fldChar', fldCharType='separate')
            run = text(p, s, st['pt'], st['cn'], st['bold'], st['latin'])
            link = tag(p._p, 'hyperlink', anchor='chap' + str(n), history=1)
            link.append(run._r)
            text(p, '\t', st['pt'], st['cn'], st['bold'], st['latin'])
            field(
                p,
                'PAGEREF chap' + str(n) + ' \\h',
                str(self.d.get('pages', {}).get(str(n), '')),
                st['pt'],
                st['cn'],
                bold=st['bold'],
                latin=st['latin'],
            )
        tag(p.add_run()._r, 'fldChar', fldCharType='end')
        marker._p.getparent().remove(marker._p)

    def write_front_pages(self):
        for idx, fp in enumerate(self.front_pages):
            if not isinstance(fp, dict) or not teacher.string(fp.get('title', '')):
                raise ValueError('front_pages 每项须包含非空 title')
            if self.has_cover or idx > 0:
                self.break_next = True
            self.para(fp['title'].strip(), 16, '黑体', True, before=22, after=36, keep=True)
            lines = fp.get('lines') or []
            if isinstance(lines, str):
                lines = [lines]
            for seg in lines:
                if str(seg).strip():
                    self.body(str(seg).strip())

    def write_abstract(self, standalone=False):
        if not self.d.get('abstract'):
            return
        at_st = teacher.style(self.rules, 'abstract_title')
        at_line = Pt(at_st['exact']) if 'exact' in at_st else at_st['multiple']
        p = self.para(
            self.abstract_heading, at_st['pt'], at_st['cn'], at_st['bold'],
            align=ALIGN_MAP[at_st['align']], line=at_line, before=at_st['before'], after=at_st['after'], keep=True,
        )
        if not standalone:
            tag(p._p.get_or_add_pPr(), 'outlineLvl', val=0)
            self.bookmark(p, self.abstract_heading, 1)
        abs_items = self.d['abstract'] if isinstance(self.d['abstract'], list) else re.split(r'\n\s*\n', self.d['abstract'])
        for seg in abs_items:
            if seg.strip():
                self.body(seg.strip())
        body_st = teacher.style(self.rules, 'body')
        kw_line = Pt(body_st['exact']) if 'exact' in body_st else body_st['multiple']
        if self.d.get('keywords') or self.mode != 'teacher':
            if self.keywords_layout == 'block':
                self.para(
                    '关键词', at_st['pt'], at_st['cn'], at_st['bold'],
                    align=ALIGN_MAP[at_st['align']], line=at_line,
                    before=at_st['before'] or 22, after=at_st['after'] or 12, keep=True,
                )
                self.para('；'.join(self.d.get('keywords', [])), body_st['pt'], body_st['cn'], False, align=Align.LEFT, line=kw_line)
            else:
                p = self.para(align=Align.LEFT, line=kw_line)
                text(p, '关键词：', body_st['pt'], body_st['cn'], True, body_st['latin'])
                text(p, '；'.join(self.d.get('keywords', [])), body_st['pt'], body_st['cn'], False, body_st['latin'])

        if self.d.get('abstract_en'):
            if standalone:
                self.break_next = True
            aet_st = teacher.style(self.rules, 'abstract_en_title')
            aet_line = Pt(aet_st['exact']) if 'exact' in aet_st else aet_st['multiple']
            self.para(
                self.abstract_en_heading, aet_st['pt'], aet_st['cn'], aet_st['bold'],
                align=ALIGN_MAP[aet_st['align']], line=aet_line, before=aet_st['before'], after=aet_st['after'], keep=True,
            )
            en_items = self.d['abstract_en'] if isinstance(self.d['abstract_en'], list) else re.split(r'\n\s*\n', self.d['abstract_en'])
            for seg in en_items:
                if seg.strip():
                    self.body(seg.strip())
            if self.d.get('keywords_en') or self.mode != 'teacher':
                if self.keywords_layout == 'block':
                    self.para(
                        'KEY WORDS', aet_st['pt'], aet_st['cn'], aet_st['bold'],
                        align=ALIGN_MAP[aet_st['align']], line=aet_line,
                        before=aet_st['before'] or 22, after=aet_st['after'] or 12, keep=True,
                    )
                    self.para('; '.join(self.d.get('keywords_en', [])), body_st['pt'], body_st['cn'], False, align=Align.LEFT, line=kw_line)
                else:
                    p = self.para(align=Align.LEFT, line=kw_line)
                    text(p, 'Keywords: ', body_st['pt'], body_st['cn'], True, body_st['latin'])
                    text(p, ', '.join(self.d.get('keywords_en', [])), body_st['pt'], body_st['cn'], False, body_st['latin'])

    def build(self):
        sections, body_index = teacher.layout_sections(self.d, self.opts)
        abs_sep = 'abstract' in sections
        toc_sep = self.toc and (
            abs_sep or self.toc_page_num in ('roman_restart', 'roman_continue', 'lower_roman_restart', 'lower_roman_continue')
        )
        has_front_sec = self.has_cover or bool(self.front_pages) or (self.toc and not toc_sep)
        marker = None

        if self.has_cover:
            self.cover()
        if self.front_pages:
            self.write_front_pages()

        if abs_sep:
            abs_num = {'roman': 'roman_restart', 'lower_roman': 'lower_roman_restart'}.get(self.abstract_page_num, 'none')
            abs_hdr = bool(self.header_spec and self.header_spec.get('scope') == 'all_numbered' and abs_num != 'none')
            if has_front_sec:
                self.section(False, num_mode=abs_num, with_header=abs_hdr)
            else:
                self.configure_section(self.doc.sections[0], abs_num, abs_hdr)
            self.write_abstract(standalone=True)

        if self.toc:
            if toc_sep:
                toc_num = self.toc_page_num if self.toc_page_num != 'none' else 'none'
                toc_hdr = bool(self.header_spec and self.header_spec.get('scope') == 'all_numbered' and toc_num != 'none')
                if has_front_sec or abs_sep:
                    self.section(False, num_mode=toc_num, with_header=toc_hdr)
                else:
                    self.configure_section(self.doc.sections[0], toc_num, toc_hdr)
                self.toc_title(self.doc.add_paragraph(), page_break=False)
            else:
                self.toc_title(self.doc.add_paragraph(), page_break=self.has_cover or bool(self.front_pages))
            marker = self.doc.add_paragraph()

        if body_index > 0:
            self.section(True, num_mode='body', with_header=bool(self.header_spec))
        else:
            self.configure_section(self.doc.sections[0], 'body', bool(self.header_spec))

        if self.body_title:
            gap = 12
            title = self.para(self.title, 18, '宋体', True, before=gap, after=gap, keep=True)
            if self.mode == 'teacher':
                teacher.format_or_check(title, teacher.style(self.rules, 'title'))
        if not abs_sep and self.d.get('abstract'):
            self.write_abstract(standalone=False)
        for e in self.d['blocks']:
            self.block(e)
        if self.refs:
            self.heading(self.d.get('reference_title', '参考文献'))
            ref_st = (
                teacher.style(self.rules, 'reference')
                if self.mode == 'teacher'
                else dict(cn='宋体', latin='Times New Roman', pt=12, bold=False, align='left', before=0, after=0, multiple=self.lines)
            )
            if self.mode == 'teacher' and 'reference' not in self.rules and 'body' in self.rules:
                bst = teacher.style(self.rules, 'body')
                if 'exact' in bst:
                    ref_st.pop('multiple', None)
                    ref_st['exact'] = bst['exact']
                elif 'multiple' in bst:
                    ref_st.pop('exact', None)
                    ref_st['multiple'] = bst['multiple']
            ref_line = Pt(ref_st['exact']) if 'exact' in ref_st else ref_st['multiple']
            for n, r in enumerate(self.refs, 1):
                p = self.para(align=ALIGN_MAP[ref_st['align']], line=ref_line, before=ref_st['before'], after=ref_st['after'])
                if self.citation_style == 'author-year':
                    text(p, r, ref_st['pt'], ref_st['cn'], ref_st['bold'], ref_st['latin'])
                else:
                    text(p, '[', ref_st['pt'], ref_st['cn'], ref_st['bold'], ref_st['latin'])
                    native.seq(p, 'Source', n, ref_st['pt'], ref_st['cn'], ref_st['bold'])
                    text(p, '] ' + r, ref_st['pt'], ref_st['cn'], ref_st['bold'], ref_st['latin'])
                p.paragraph_format.keep_together = True
                p.paragraph_format.left_indent = Pt(24)
                p.paragraph_format.first_line_indent = Pt(-24)

        self.in_appendix = True
        for e in self.d.get('appendix', []):
            self.block(e)
        if self.d.get('thanks'):
            self.break_next = True
            self.heading('致谢')
            th_items = self.d['thanks'] if isinstance(self.d['thanks'], list) else re.split(r'\n\s*\n', self.d['thanks'])
            for seg in th_items:
                if seg.strip():
                    self.body(seg.strip())

        if self.citation_style == 'numeric' and self.cited != list(range(1, len(self.refs) + 1)):
            raise ValueError('Citations must match references in order of first use')
        if self.toc:
            self.fill_toc(marker)
        if self.formula_records:
            native.write_formula_sources_part(self.doc, self.formula_records)
        return self.doc


__all__ = [
    'DEFAULT_COVER_FIELDS',
    'DEFAULT_MARGINS',
    'LONG_TABLE_THRESHOLD',
    'Report',
    'VALID_PROFILES',
    'format_note_text',
]

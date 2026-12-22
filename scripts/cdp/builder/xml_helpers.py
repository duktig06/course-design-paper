"""Low-level OOXML XML/paragraph/table formatting helpers for Word report building."""
from __future__ import annotations

from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH as Align
from docx.oxml import OxmlElement as E
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor


def tag(parent, key, **attrs):
    e = E('w:' + key)
    for k, v in attrs.items():
        e.set(qn('w:' + k), str(v))
    parent.append(e)
    return e


def font(run, cn='宋体', size=12, b=False, latin='Times New Roman'):
    run.font.name = latin
    run.font.size = Pt(size)
    run.bold = b
    run.font.color.rgb = RGBColor(0, 0, 0)
    fs = run._element.get_or_add_rPr().get_or_add_rFonts()
    for key in list(fs.attrib):
        if 'theme' in key.lower():
            del fs.attrib[key]
    fs.set(qn('w:eastAsia'), cn)
    return run


def fmt(p, align=Align.CENTER, line=1, before=0, after=0, keep=False, keep_together=False):
    p.alignment = align
    pf = p.paragraph_format
    pf.line_spacing = line
    pf.space_before = Pt(before)
    pf.space_after = Pt(after)
    pf.keep_with_next = keep
    pf.widow_control = True
    if keep_together:
        pf.keep_together = True
    prop = p._p.get_or_add_pPr()
    if prop.find(qn('w:snapToGrid')) is None:
        node = tag(prop, 'snapToGrid', val='0')
        prop.insert_element_before(node, 'w:spacing', 'w:ind', 'w:jc', 'w:sectPr')
    return p


def text(p, s, sz=12, cn='宋体', bold=False, latin='Times New Roman'):
    return font(p.add_run(str(s)), cn, sz, bold, latin)


def field(p, cmd, cache='', size=9, cn='宋体', page=False, bold=False, latin='Times New Roman'):
    tag(p.add_run()._r, 'fldChar', fldCharType='begin')
    ins = tag(p.add_run()._r, 'instrText')
    ins.set(qn('xml:space'), 'preserve')
    ins.text = ' ' + cmd + ' '
    tag(p.add_run()._r, 'fldChar', fldCharType='separate')
    if cache:
        r = text(p, cache, size, cn, bold, latin)
        if page:
            r.font.name = '宋体'
            r.font.size = Pt(9)
    tag(p.add_run()._r, 'fldChar', fldCharType='end')


def grid(doc, widths, rows):
    t = doc.add_table(rows=rows, cols=len(widths))
    t.autofit = False
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    twips = [Cm(w).twips for w in widths]
    tgrid = t._tbl.tblGrid
    if tgrid is not None:
        cols = tgrid.findall(qn('w:gridCol'))
        for gc, tw_val in zip(cols, twips):
            gc.set(qn('w:w'), str(tw_val))
    for col, w, tw_val in zip(t.columns, widths, twips):
        col.width = Cm(w)
        for c in col.cells:
            c.width = Cm(w)
            tcw = c._tc.get_or_add_tcPr().find(qn('w:tcW'))
            if tcw is not None:
                tcw.set(qn('w:w'), str(tw_val))
                tcw.set(qn('w:type'), 'dxa')
    prop = t._tbl.tblPr
    tw = prop.find(qn('w:tblW'))
    tw.set(qn('w:w'), str(sum(twips)))
    tw.set(qn('w:type'), 'dxa')
    if prop.find(qn('w:tblLayout')) is None:
        tag(prop, 'tblLayout', type='fixed')
    for r in t.rows:
        tag(r._tr.get_or_add_trPr(), 'cantSplit')
    return t


def border(p, keys, size):
    for k in keys.split():
        tag(p, k, val='single' if size else 'nil', sz=size, color='000000')


def outline(t, size):
    border(tag(t._tbl.tblPr, 'tblBorders'), 'top left bottom right insideH insideV', size)


__all__ = ['Align', 'border', 'field', 'fmt', 'font', 'grid', 'outline', 'tag', 'text']

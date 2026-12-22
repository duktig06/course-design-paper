"""PDF-based visual anomaly detection and bounded Auto-Fit layout repair engine.

Detects 5 classes of real visual layout defects from rendered PDF coordinates:
1. ``large_bottom_whitespace`` (> 32% empty bottom area on non-chapter-end pages)
2. ``justified_stretch`` (abnormal intra-line inter-word gap > 2.5x normal char width)
3. ``orphan_heading`` (heading stranded at the bottom of a page)
4. ``table_header_wrap`` (short 2-4 CJK header cell wrapped onto multiple lines)
5. ``overflow_or_clip`` (image, table rule, formula, or text box extending past body margins)
"""
from __future__ import annotations

import copy
import re
from typing import Any

import pypdfium2 as pdf

from citation_tokens import plain_rich

WHITESPACE_THRESHOLD = 0.32
MAX_AUTOFIT_ROUNDS = 2
MIN_FIGURE_WIDTH_CM = 9.5
MAX_WIDTH_DELTA_RATIO = 0.12

_ANOMALY_LABELS = {
    'large_bottom_whitespace': '页底留白',
    'justified_stretch': '拉散行',
    'orphan_heading': '孤立标题',
    'table_header_wrap': '表头折行',
    'overflow_or_clip': '版心越界',
}


def _tight(s: str) -> str:
    return re.sub(r'\s+', '', s)


def _norm_heading(s: str) -> str:
    s = re.sub(r'[\u200b-\u200d\ufeff]', '', str(s))
    s = s.replace('\u3000', ' ').replace('\xa0', ' ')
    return re.sub(r'\s+', '', s)


def _table_y_bands(page, body_width_pt: float) -> list[tuple[float, float]]:
    """Estimate vertical ``(y_min, y_max)`` bands occupied by tables from full-width horizontal rules."""
    rule_ys: list[float] = []
    for obj in page.get_objects(filter=[pdf.raw.FPDF_PAGEOBJ_PATH]):
        bounds = getattr(obj, 'get_bounds', None) or getattr(obj, 'get_pos', None)
        if not bounds:
            continue
        x0, y0, x1, y1 = bounds()
        if abs((x1 - x0) - body_width_pt) < 12.0 and (y1 - y0) <= 5.0:
            rule_ys.append((y0 + y1) / 2.0)
    if len(rule_ys) < 2:
        return []
    rule_ys.sort()
    # Group horizontal rules into table bands (top rule to bottom rule within 450pt)
    bands: list[tuple[float, float]] = []
    cur_lo = rule_ys[0]
    cur_hi = rule_ys[0]
    for ry in rule_ys[1:]:
        if ry - cur_hi <= 450.0:
            cur_hi = ry
        else:
            if cur_hi > cur_lo + 10.0:
                bands.append((cur_lo - 4.0, cur_hi + 4.0))
            cur_lo = cur_hi = ry
    if cur_hi > cur_lo + 10.0:
        bands.append((cur_lo - 4.0, cur_hi + 4.0))
    return bands


def _detect_justified_stretch(page, body_bottom: float, body_top: float, left_x: float, right_x: float) -> list[dict[str, Any]]:
    """Detect abnormal horizontal whitespace rivers on justified text lines using PDF charboxes."""
    hits: list[dict[str, Any]] = []
    body_w = max(100.0, right_x - left_x)
    table_bands = _table_y_bands(page, body_w)

    tp = page.get_textpage()
    try:
        n_chars = tp.count_chars()
        if n_chars <= 0:
            return hits
        raw_chars: list[tuple[float, float, float, float, str]] = []
        for idx in range(n_chars):
            ch = tp.get_text_range(idx, 1)
            if not ch or ch.isspace():
                continue
            try:
                l_x, b_y, r_x, t_y = tp.get_charbox(idx)
            except Exception:
                continue
            if b_y <= body_bottom + 2 or t_y >= body_top + 2:
                continue
            w = r_x - l_x
            if w <= 0.1 or w > 40:
                continue
            y_mid = (b_y + t_y) / 2.0
            if any(lo <= y_mid <= hi for lo, hi in table_bands):
                continue
            raw_chars.append((y_mid, l_x, r_x, w, ch))
    finally:
        tp.close()

    if not raw_chars:
        return hits

    # Cluster characters into visual lines using a 6pt vertical band tolerance
    raw_chars.sort(key=lambda item: -item[0])
    clustered_lines: list[list[tuple[float, float, float, float, str]]] = []
    for item in raw_chars:
        if clustered_lines and abs(item[0] - clustered_lines[-1][0][0]) <= 6.0:
            clustered_lines[-1].append(item)
        else:
            clustered_lines.append([item])

    for chars in clustered_lines:
        if len(chars) < 8:
            continue
        chars.sort(key=lambda c: c[1])
        line_text = ''.join(c[4] for c in chars)
        if '....' in line_text or '\t' in line_text or re.match(r'^(?:表|图|式\()', line_text):
            continue
        span = chars[-1][2] - chars[0][1]
        if span < body_w * 0.85:
            continue
        widths = sorted(c[3] for c in chars)
        med_w = max(5.0, widths[len(widths) // 2])
        max_gap = 0.0
        big_gaps = 0
        for (_y1, _l1, r1, _w1, _c1), (_y2, l2, _r2, _w2, _c2) in zip(chars, chars[1:]):
            gap = l2 - r1
            if gap > max_gap:
                max_gap = gap
            if gap > med_w * 2.5 and gap >= 24.0:
                big_gaps += 1
        if big_gaps >= 2 or (big_gaps == 1 and max_gap > med_w * 3.5 and not re.search(r'\(\d+\)$', line_text)):
            hits.append({
                'kind': 'justified_stretch',
                'max_gap_pt': round(max_gap, 1),
                'excerpt': line_text[:45],
            })
            if len(hits) >= 2:
                break
    return hits


def _detect_overflow_or_clip(page, left_x: float, right_x: float, body_bottom: float, body_top: float) -> dict[str, Any] | None:
    """Detect images, paths, or text objects extending past configured left/right body margins."""
    tol = 5.5
    worst_overflow = 0.0
    worst_side = ''
    for obj in page.get_objects():
        bounds = getattr(obj, 'get_bounds', None) or getattr(obj, 'get_pos', None)
        if not bounds:
            continue
        x0, y0, x1, y1 = bounds()
        if y1 <= body_bottom + 2 or y0 >= body_top + 2:
            continue
        if x1 - x0 <= 0.5 or y1 - y0 <= 0.5:
            continue
        if x0 < left_x - tol:
            ov = left_x - x0
            if ov > worst_overflow:
                worst_overflow = ov
                worst_side = 'left'
        if x1 > right_x + tol:
            ov = x1 - right_x
            if ov > worst_overflow:
                worst_overflow = ov
                worst_side = 'right'
    if worst_overflow > tol:
        return {
            'kind': 'overflow_or_clip',
            'side': worst_side,
            'overflow_pt': round(worst_overflow, 1),
        }
    return None


def _detect_table_header_wrap(page, page_text: str, table_blocks_on_page: list[dict[str, Any]]) -> list[dict[str, Any]]:
    """Detect short (2-4 CJK char) three-line table headers squeezed into 2+ wrapped lines."""
    hits: list[dict[str, Any]] = []
    if not table_blocks_on_page:
        return hits
    lines = [_tight(ln) for ln in page_text.splitlines() if ln.strip()]
    for tbl in table_blocks_on_page:
        rows = tbl.get('rows') or []
        if not rows or not isinstance(rows[0], list):
            continue
        for cell in rows[0]:
            cell_t = _tight(str(cell))
            # Check short Chinese headers (2-4 CJK chars) that should stay on a single line
            if 2 <= len(cell_t) <= 4 and re.fullmatch(r'[\u4e00-\u9fff]{2,4}', cell_t):
                if cell_t not in ''.join(lines):
                    continue
                if any(cell_t in ln for ln in lines):
                    continue
                # Cell characters exist on page but NOT on any single line -> wrapped!
                hits.append({
                    'kind': 'table_header_wrap',
                    'header_cell': cell_t,
                    'table': tbl.get('table', ''),
                })
                break
    return hits


def _classify_next_page_start(
    doc,
    next_i: int,
    next_lines: list[str],
    report,
    heading_set: set[str],
) -> tuple[str, str | None]:
    """Identify whether ``next_i`` starts with a heading, figure, table, or regular paragraph."""
    if next_lines and _norm_heading(next_lines[0]) in heading_set:
        return 'heading', next_lines[0]
    next_page = doc[next_i]
    try:
        next_has_img = any(o.type == pdf.raw.FPDF_PAGEOBJ_IMAGE for o in next_page.get_objects())
    finally:
        next_page.close()

    # Check if top of next page has a table caption (e.g., 表1 ...) or figure caption
    top_text = '\n'.join(next_lines[:4])
    app_num = getattr(report, 'appendix_numbering', 'continuous')
    all_blocks = list(report.d.get('blocks', [])) + list(report.d.get('appendix', []))

    # Match table caption near the top of the next page
    tab_idx = 0
    fig_idx = 0
    for b in all_blocks:
        if not isinstance(b, dict):
            continue
        if 'table' in b:
            tab_idx += 1
            cap = _tight(plain_rich(f'表{tab_idx}' + b['table'], short=False, appendix_numbering=app_num))
            if any(_tight(ln).startswith(cap[:min(len(cap), 8)]) for ln in next_lines[:3]):
                return 'table', b['table']
        elif 'figure' in b:
            fig_idx += 1
            cap = _tight(plain_rich(f'图{fig_idx}' + b['figure'], short=False, appendix_numbering=app_num))
            if next_has_img and (cap in _tight('\n'.join(next_lines)) or next_has_img):
                return 'figure', b['figure']

    if next_has_img:
        return 'figure', None
    if re.search(r'^表\s*\d+', top_text, re.M):
        return 'table', None
    return 'paragraph', None


def detect_visual_anomalies(doc, report, stats: dict[str, Any], pages: list[str], footers: dict[int, list[int]]) -> list[dict[str, Any]]:
    """Run all 5 visual anomaly detectors across body pages and populate ``stats['visual_anomalies']``."""
    anomalies: list[dict[str, Any]] = []
    heading_set = {_norm_heading(s) for _, s, _ in report.entries}
    h1_set = {_norm_heading(s) for _, s, lvl in report.entries if lvl == 1}
    body_indices = sorted(footers)
    body_bottom = report.margins[1] * 72 / 2.54
    left_x = report.margins[2] * 72 / 2.54

    # Map physical page index -> table blocks appearing on that page
    all_blocks = list(report.d.get('blocks', [])) + list(report.d.get('appendix', []))
    app_num = getattr(report, 'appendix_numbering', 'continuous')
    tables_by_page: dict[int, list[dict[str, Any]]] = {}
    t_num = 0
    for b in all_blocks:
        if isinstance(b, dict) and 'table' in b:
            t_num += 1
            cap = _tight(plain_rich(f'表{t_num}' + b['table'], short=False, appendix_numbering=app_num))
            for k in body_indices:
                if cap in _tight(pages[k]):
                    tables_by_page.setdefault(k, []).append(b)
                    break

    for idx_pos, phys_i in enumerate(body_indices):
        lines = [ln.strip() for ln in pages[phys_i].splitlines() if ln.strip()]
        if not lines:
            continue
        page = doc[phys_i]
        try:
            page_w = page.get_width()
            page_h = page.get_height()
            body_top = page_h - report.margins[0] * 72 / 2.54
            right_x = page_w - report.margins[3] * 72 / 2.54
            body_span = max(100.0, body_top - body_bottom)

            # 1) Orphan heading
            if idx_pos < len(body_indices) - 1:
                last_line = _norm_heading(lines[-1])
                if last_line in heading_set:
                    msg = f'物理页{phys_i+1}底部疑似孤立标题「{lines[-1][:30]}」，请核对标题与后续正文是否保持同页'
                    anomalies.append({
                        'page': phys_i + 1,
                        'kind': 'orphan_heading',
                        'label': _ANOMALY_LABELS['orphan_heading'],
                        'message': msg,
                        'fix_hint': '检查标题段 keep_with_next 并调整前后图宽',
                    })

                # 2) Large bottom whitespace (> 32% on non-chapter-end pages)
                min_y = body_top
                for obj in page.get_objects():
                    bounds = getattr(obj, 'get_bounds', None) or getattr(obj, 'get_pos', None)
                    if not bounds:
                        continue
                    _x, y, _r, t = bounds()
                    if y > body_bottom + 4 and t < body_top + 4 and y < min_y:
                        min_y = y
                empty_ratio = (min_y - body_bottom) / body_span
                next_i = body_indices[idx_pos + 1]
                next_lines = [ln.strip() for ln in pages[next_i].splitlines() if ln.strip()]
                next_starts_h1 = bool(next_lines and _norm_heading(next_lines[0]) in h1_set)
                if empty_ratio > WHITESPACE_THRESHOLD and not next_starts_h1:
                    next_kind, target_title = _classify_next_page_start(doc, next_i, next_lines, report, heading_set)
                    if next_kind == 'figure':
                        hint = '适当微调下一页插图 width/max_height 以消除页尾大面积留白'
                    elif next_kind == 'table':
                        hint = '为下一页中等表格开启 allow_split: true 并启用重复表头以消除半页空白'
                    else:
                        hint = '核对是否存在超大不可拆分块或手工分页符，可适当调整图宽或拆分长表'
                    msg = f'物理页{phys_i+1}底部留白约占版心 {round(empty_ratio*100)}%（下一页起始：{next_kind}）'
                    anomalies.append({
                        'page': phys_i + 1,
                        'kind': 'large_bottom_whitespace',
                        'label': f'留白{round(empty_ratio*100)}%',
                        'empty_ratio': round(empty_ratio, 3),
                        'next_page': next_i + 1,
                        'next_page_kind': next_kind,
                        'next_page_has_image': next_kind == 'figure',
                        'target_title': target_title,
                        'message': msg,
                        'fix_hint': hint,
                    })

            # 3) Justified stretch detection
            for sh in _detect_justified_stretch(page, body_bottom, body_top, left_x, right_x):
                anomalies.append({
                    'page': phys_i + 1,
                    'kind': 'justified_stretch',
                    'label': _ANOMALY_LABELS['justified_stretch'],
                    'max_gap_pt': sh['max_gap_pt'],
                    'excerpt': sh['excerpt'],
                    'message': f'物理页{phys_i+1}存在两端对齐拉散行（最大间距 {sh["max_gap_pt"]}pt）：{sh["excerpt"]}',
                    'fix_hint': '检查该行是否含长 URL/英文标识符，必要时改左对齐或适度断行',
                })

            # 4) Overflow / clip detection
            ov = _detect_overflow_or_clip(page, left_x, right_x, body_bottom, body_top)
            if ov is not None:
                anomalies.append({
                    'page': phys_i + 1,
                    'kind': 'overflow_or_clip',
                    'label': _ANOMALY_LABELS['overflow_or_clip'],
                    'side': ov['side'],
                    'overflow_pt': ov['overflow_pt'],
                    'message': f'物理页{phys_i+1}存在元素超出{ov["side"]}版心边界约 {ov["overflow_pt"]}pt',
                    'fix_hint': '缩小对应图片/表格宽度或拆分过宽公式',
                })

            # 5) Table header multi-line wrap detection
            for wh in _detect_table_header_wrap(page, pages[phys_i], tables_by_page.get(phys_i, [])):
                anomalies.append({
                    'page': phys_i + 1,
                    'kind': 'table_header_wrap',
                    'label': _ANOMALY_LABELS['table_header_wrap'],
                    'header_cell': wh['header_cell'],
                    'table': wh['table'],
                    'message': f'物理页{phys_i+1}表格「{wh["table"]}」表头单元格「{wh["header_cell"]}」发生异常折行',
                    'fix_hint': '适当增大该列 widths 权重或精简表头用词',
                })
        finally:
            page.close()

    stats['visual_anomalies'] = anomalies
    # Backward-compatible layout_suggestions mirror
    stats['layout_suggestions'] = [
        {k: v for k, v in a.items() if k != 'label'}
        for a in anomalies
        if a['kind'] in ('orphan_heading', 'large_bottom_whitespace')
    ]
    for a in anomalies:
        if a['kind'] in ('orphan_heading', 'large_bottom_whitespace', 'overflow_or_clip', 'table_header_wrap'):
            if a['message'] not in stats['review']:
                stats['review'].append(a['message'])
    return anomalies


def plan_auto_fit_patch(
    draft_data: dict[str, Any],
    anomalies: list[dict[str, Any]],
    original_widths: dict[str, float],
    body_width_cm: float,
    round_num: int,
) -> tuple[dict[str, Any], list[dict[str, Any]]]:
    """Compute bounded, non-destructive Auto-Fit adjustments for ``large_bottom_whitespace`` anomalies.

    Strict bounds:
    - Never changes text, headings, or section order.
    - Medium tables starting on the next page -> enable ``allow_split: True``.
    - Figures starting on the next page -> shrink ``width`` by up to 12% total (never < 9.5 cm).
    """
    ws_anoms = [a for a in anomalies if a.get('kind') == 'large_bottom_whitespace']
    if not ws_anoms:
        return draft_data, []

    patched = copy.deepcopy(draft_data)
    actions: list[dict[str, Any]] = []
    containers = [patched.get('blocks', []), patched.get('appendix', [])]

    for anom in ws_anoms:
        next_kind = anom.get('next_page_kind')
        target_title = anom.get('target_title')

        if next_kind == 'table':
            for items in containers:
                for b in items:
                    if not isinstance(b, dict) or 'table' not in b:
                        continue
                    if target_title and b['table'] != target_title:
                        continue
                    if b.get('allow_split') is True:
                        continue
                    rows = b.get('rows') or []
                    if len(rows) >= 3:
                        b['allow_split'] = True
                        actions.append({
                            'round': round_num,
                            'page': anom['page'],
                            'kind': 'enable_table_allow_split',
                            'target': b['table'],
                            'empty_ratio_before': anom['empty_ratio'],
                            'detail': f'自动为表「{b["table"]}」开启 allow_split=True 与重复表头以消除第{anom["page"]}页留白',
                        })
                        break
                if actions and actions[-1]['page'] == anom['page']:
                    break

        elif next_kind == 'figure':
            for items in containers:
                for idx, b in enumerate(items):
                    if not isinstance(b, dict) or 'figure' not in b:
                        continue
                    if target_title and b['figure'] != target_title:
                        continue
                    fkey = f"{b['figure']}#{idx}"
                    orig_w = original_widths.setdefault(fkey, min(body_width_cm, float(b.get('width', 14.5))))
                    cur_w = min(body_width_cm, float(b.get('width', orig_w)))
                    min_allowed = max(MIN_FIGURE_WIDTH_CM, round(orig_w * (1.0 - MAX_WIDTH_DELTA_RATIO), 2))
                    if cur_w <= min_allowed + 0.05:
                        continue
                    # Step shrink by 6% per round (up to 12% total across 2 rounds)
                    step_w = max(min_allowed, round(cur_w * 0.94, 2))
                    if step_w < cur_w - 0.05:
                        b['width'] = step_w
                        actions.append({
                            'round': round_num,
                            'page': anom['page'],
                            'kind': 'adjust_figure_width',
                            'target': b['figure'],
                            'from_cm': round(cur_w, 2),
                            'to_cm': step_w,
                            'delta_pct': round((step_w - orig_w) / orig_w * 100, 1),
                            'empty_ratio_before': anom['empty_ratio'],
                            'detail': f'在 ±12% 边界内微调图「{b["figure"]}」宽度 {round(cur_w, 2)}cm -> {step_w}cm',
                        })
                        break
                if actions and actions[-1]['page'] == anom['page']:
                    break

    return patched, actions


__all__ = [
    'MAX_AUTOFIT_ROUNDS',
    'MAX_WIDTH_DELTA_RATIO',
    'MIN_FIGURE_WIDTH_CM',
    'WHITESPACE_THRESHOLD',
    'detect_visual_anomalies',
    'plan_auto_fit_patch',
]

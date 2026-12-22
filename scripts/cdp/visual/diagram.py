"""4-tier graceful-degradation academic diagram & publication chart engine.

Supports 6 coursework / thesis visual types:
1. Layered system architecture (``layers``) -> ``.drawio`` + ``.svg`` + 300 DPI ``.png``
2. Entity-Relationship / E-R diagram (``er``) -> ``.svg`` + 300 DPI ``.png``
3. Flowchart / State Machine / Call Graph (``flow`` / ``state`` / ``callgraph``) -> ``.svg`` + 300 DPI ``.png``
4. Academic statistical charts (``bar``, ``grouped_bar``, ``line``, ``scatter``, ``box``)
   with error bars and grayscale-distinguishable hatch patterns -> 300 DPI ``.png``
5. Declarative SVG (``*.svg`` or ``{"svg": "..."}``) -> 300 DPI rasterized ``.png``
6. Offline Mermaid (``*.mmd`` or ``{"mermaid": "..."}``) for flowchart/sequence/ER/state/class -> ``.svg`` + 300 DPI ``.png``

4-tier degradation:
- Tier 1: Built-in high-craft SVG + local Chrome/Edge headless CDP 300 DPI rasterization
- Tier 2: Matplotlib (optional) for statistical charts
- Tier 3: Enhanced Pillow renderer (300 DPI, grayscale hatch fills, auto CJK font)
- Tier 4: Vector ``.svg`` / ``.drawio`` emission if raster backend is unavailable
"""
from __future__ import annotations

import html as html_lib
import json
import math
import re
import statistics
from pathlib import Path
from typing import Any
from xml.etree import ElementTree as ET

from PIL import Image, ImageDraw, ImageFont

CJK_FONT_CANDIDATES = (
    '/System/Library/Fonts/PingFang.ttc',
    '/System/Library/Fonts/STHeiti Light.ttc',
    '/System/Library/Fonts/STHeiti Medium.ttc',
    '/System/Library/Fonts/Supplemental/Songti.ttc',
    '/Library/Fonts/Arial Unicode.ttf',
    'C:\\Windows\\Fonts\\msyh.ttc',
    'C:\\Windows\\Fonts\\simhei.ttf',
    'C:\\Windows\\Fonts\\simsun.ttc',
    'C:\\Windows\\Fonts\\simkai.ttf',
    '/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc',
    '/usr/share/fonts/opentype/noto/NotoSerifCJK-Regular.ttc',
    '/usr/share/fonts/truetype/wqy/wqy-zenhei.ttc',
    '/usr/share/fonts/truetype/wqy/wqy-microhei.ttc',
    '/usr/share/fonts/truetype/droid/DroidSansFallbackFull.ttf',
)

# Print-safe, high-contrast academic colorblind & grayscale-distinguishable palette
PALETTE = ('#1F4E79', '#2E8B57', '#C0504D', '#7F6000', '#5B4B8A', '#3B7EA1')
HATCHES = ('', '///', '\\\\\\', 'xxx', '...', '---')
_SVG_FONT_STACK = '"PingFang SC", "Microsoft YaHei", "Noto Sans CJK SC", "SimHei", "Songti SC", sans-serif'


_FALLBACK_TTF_CANDIDATES = (
    '/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf',
    '/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf',
    '/usr/share/fonts/truetype/freefont/FreeSans.ttf',
    '/System/Library/Fonts/Helvetica.ttc',
    'C:\\Windows\\Fonts\\arial.ttf',
)


def find_cjk_font() -> Path | None:
    for candidate in CJK_FONT_CANDIDATES:
        p = Path(candidate)
        if p.is_file():
            return p
    return None


def _load_font(font_path: Path | None, size: int):
    """Load TrueType font at ``size`` px, falling back cleanly when CJK fonts are absent."""
    if font_path and Path(font_path).is_file():
        return ImageFont.truetype(str(font_path), size)
    for candidate in _FALLBACK_TTF_CANDIDATES:
        p = Path(candidate)
        if p.is_file():
            try:
                return ImageFont.truetype(str(p), size)
            except OSError:
                continue
    try:
        return ImageFont.load_default(size=size)
    except TypeError:
        return ImageFont.load_default()


def _nice_ticks(vmin: float, vmax: float, count: int = 5) -> tuple[float, float, list[float]]:
    span = max(vmax - vmin, 1e-9)
    raw_step = span / count
    mag = 10 ** math.floor(math.log10(raw_step))
    norm = raw_step / mag
    step = (1 if norm <= 1 else 2 if norm <= 2 else 5 if norm <= 5 else 10) * mag
    lo = math.floor(vmin / step) * step
    hi = math.ceil(vmax / step) * step
    ticks = []
    cur = lo
    while cur <= hi + step * 1e-6:
        ticks.append(round(cur, 6))
        cur += step
    return lo, hi, ticks


def _fmt_num(v: float) -> str:
    if abs(v - round(v)) < 1e-6:
        return str(int(round(v)))
    return f'{v:.2f}'.rstrip('0').rstrip('.')


def _esc(s: Any) -> str:
    return html_lib.escape(str(s), quote=True)


def _rasterize_svg_via_cdp(svg_str: str, out_png: Path, *, width: int = 1200, height: int = 800, scale: float = 2.0) -> bool:
    """Tier 1: Rasterize SVG to 300 DPI anti-aliased PNG via zero-dependency Chrome/Edge CDP."""
    try:
        from cdp.visual.capture import find_browser, render_html_to_png
        browser = find_browser()
        if not browser:
            return False
        doc_html = (
            '<!doctype html><html><head><meta charset="utf-8">'
            '<style>html,body{margin:0;padding:0;background:#ffffff;}'
            '#diagram-root{display:inline-block;padding:16px;background:#ffffff;}'
            'svg{display:block;font-family:' + _SVG_FONT_STACK + ';}</style>'
            '</head><body><div id="diagram-root">' + svg_str + '</div></body></html>'
        )
        render_html_to_png(
            doc_html,
            out_png,
            width=max(400, min(2400, width + 64)),
            height=max(300, min(2400, height + 64)),
            scale=scale,
            clip_selector='#diagram-root',
            browser_exe=browser,
        )
        return out_png.is_file()
    except Exception:
        return False


def _draw_pillow_hatch(draw: ImageDraw.ImageDraw, x0: float, y0: float, x1: float, y1: float, pattern_idx: int) -> None:
    """Overlay crisp white hatch lines on Pillow bars for grayscale-print distinguishability."""
    step = 18
    kind = pattern_idx % 5
    if kind == 0:
        return  # solid
    ix0, iy0, ix1, iy1 = int(x0) + 3, int(y0) + 3, int(x1) - 3, int(y1) - 3
    if ix1 <= ix0 or iy1 <= iy0:
        return
    if kind in (1, 3):  # forward diagonal /
        d = -(iy1 - iy0)
        while d < (ix1 - ix0) + (iy1 - iy0):
            ax = max(ix0, ix0 + d)
            ay = iy1 - (ax - (ix0 + d))
            bx = min(ix1, ix0 + d + (iy1 - iy0))
            by = iy1 - (bx - (ix0 + d))
            if ax < bx and by < ay:
                draw.line([(ax, ay), (bx, by)], fill='#FFFFFF', width=2)
            d += step
    if kind in (2, 3):  # backward diagonal \
        d = -(iy1 - iy0)
        while d < (ix1 - ix0) + (iy1 - iy0):
            ax = max(ix0, ix0 + d)
            ay = iy0 + (ax - (ix0 + d))
            bx = min(ix1, ix0 + d + (iy1 - iy0))
            by = iy0 + (bx - (ix0 + d))
            if ax < bx and ay < by:
                draw.line([(ax, ay), (bx, by)], fill='#FFFFFF', width=2)
            d += step
    if kind == 4:  # horizontal stripes
        yy = iy0 + 10
        while yy < iy1:
            draw.line([(ix0, yy), (ix1, yy)], fill='#FFFFFF', width=2)
            yy += step


def _try_matplotlib_chart(data: dict[str, Any], out: Path, font_path: Path | None) -> Path | None:
    """Tier 2: Optional 300 DPI Matplotlib publication-grade chart backend."""
    if data.get('backend') == 'pillow':
        return None
    try:
        import matplotlib  # type: ignore
        matplotlib.use('Agg')
        import matplotlib.pyplot as plt  # type: ignore
        from matplotlib import font_manager  # type: ignore
    except ImportError:
        return None

    kind = data.get('chart')
    if kind not in ('bar', 'grouped_bar', 'line', 'scatter', 'box'):
        return None
    fp = font_manager.FontProperties(fname=str(font_path)) if (font_path and Path(font_path).is_file()) else None
    fig, ax = plt.subplots(figsize=(7.2, 4.4), dpi=300)
    cats = data.get('categories', [])
    series = data.get('series', [])
    x = list(range(len(cats)))

    if kind in ('bar', 'grouped_bar'):
        n = max(1, len(series))
        w = 0.72 / n
        for idx, s in enumerate(series):
            offs = [xi - 0.36 + w * (idx + 0.5) for xi in x]
            yerr = s.get('yerr')
            ax.bar(
                offs,
                s['values'],
                width=w * 0.92,
                label=s.get('name', f'S{idx+1}'),
                color=PALETTE[idx % len(PALETTE)],
                hatch=HATCHES[idx % len(HATCHES)],
                edgecolor='#1A1A1A',
                linewidth=0.7,
                yerr=yerr,
                capsize=3 if yerr else 0,
            )
        ax.set_xticks(x)
        ax.set_xticklabels(cats, fontproperties=fp)
    elif kind == 'line':
        markers = ('o', 's', '^', 'D', 'v', 'P')
        linestyles = ('-', '--', '-.', ':', '-', '--')
        for idx, s in enumerate(series):
            yerr = s.get('yerr')
            kw = dict(
                marker=markers[idx % len(markers)],
                linestyle=linestyles[idx % len(linestyles)],
                label=s.get('name', f'S{idx+1}'),
                color=PALETTE[idx % len(PALETTE)],
            )
            if yerr:
                ax.errorbar(x, s['values'], yerr=yerr, capsize=3, **kw)
            else:
                ax.plot(x, s['values'], **kw)
        ax.set_xticks(x)
        ax.set_xticklabels(cats, fontproperties=fp)
    elif kind == 'scatter':
        markers = ('o', 's', '^', 'D', 'v', 'P')
        for idx, s in enumerate(series):
            xs = s.get('x', x)
            ax.scatter(xs, s['values'], marker=markers[idx % len(markers)], label=s.get('name', f'S{idx+1}'), color=PALETTE[idx % len(PALETTE)])
    elif kind == 'box':
        groups = [s['values'] for s in series]
        labels = [s.get('name', f'G{i+1}') for i, s in enumerate(series)]
        bp = ax.boxplot(groups, patch_artist=True, labels=labels)
        for idx, box in enumerate(bp['boxes']):
            box.set_facecolor(PALETTE[idx % len(PALETTE)])
            box.set_alpha(0.75)
        if fp:
            for lbl in ax.get_xticklabels():
                lbl.set_fontproperties(fp)

    if data.get('title'):
        ax.set_title(str(data['title']), fontproperties=fp, fontsize=12)
    if data.get('xlabel'):
        ax.set_xlabel(str(data['xlabel']), fontproperties=fp)
    if data.get('ylabel'):
        ax.set_ylabel(str(data['ylabel']), fontproperties=fp)
    ax.grid(axis='y', linestyle='--', alpha=0.35)
    ax.spines['top'].set_visible(False)
    ax.spines['right'].set_visible(False)
    if kind != 'box' and (len(series) > 1 or any(s.get('name') for s in series)):
        ax.legend(prop=fp, frameon=False)
    fig.tight_layout()
    out_dir = Path(out)
    out_dir.mkdir(parents=True, exist_ok=True)
    ext = 'svg' if data.get('format') == 'svg' else 'png'
    target = out_dir / f'chart.{ext}'
    fig.savefig(target, dpi=300)
    plt.close(fig)
    return target


def build_chart(data: dict[str, Any], out: Path, font_path: Path | None = None) -> Path:
    """Render a crisp, publication-ready grayscale-distinguishable academic chart (bar/grouped_bar/line/scatter/box)."""
    mpl_out = _try_matplotlib_chart(data, out, font_path)
    if mpl_out is not None:
        return mpl_out
    kind = data.get('chart')
    if kind not in ('bar', 'grouped_bar', 'line', 'scatter', 'box'):
        raise ValueError('chart 仅支持 bar、grouped_bar、line、scatter 或 box')

    series = data.get('series')
    if not isinstance(series, list) or not series or len(series) > len(PALETTE):
        raise ValueError(f'series 须为 1～{len(PALETTE)} 组数据序列')

    categories = data.get('categories')
    if kind in ('bar', 'grouped_bar', 'line'):
        if not isinstance(categories, list) or not categories or not all(isinstance(c, str) and c.strip() for c in categories):
            raise ValueError('chart 须提供非空字符串数组 categories')
        for s in series:
            vals = s.get('values') if isinstance(s, dict) else None
            if not isinstance(vals, list) or len(vals) != len(categories) or not all(isinstance(v, (int, float)) and math.isfinite(v) for v in vals):
                raise ValueError('每组 series 须包含与 categories 等长的数值数组 values')
    elif kind == 'box':
        categories = [str(s.get('name', f'G{i+1}')) for i, s in enumerate(series)]
        for s in series:
            vals = s.get('values') if isinstance(s, dict) else None
            if not isinstance(vals, list) or len(vals) < 2 or not all(isinstance(v, (int, float)) and math.isfinite(v) for v in vals):
                raise ValueError('box 图每组 series 须包含至少 2 个数值')
    elif kind == 'scatter':
        for s in series:
            vals = s.get('values') if isinstance(s, dict) else None
            if not isinstance(vals, list) or not vals or not all(isinstance(v, (int, float)) and math.isfinite(v) for v in vals):
                raise ValueError('scatter 每组 series 须包含非空数值数组 values')

    W, H = 1800, 1100
    img = Image.new('RGB', (W, H), 'white')
    draw = ImageDraw.Draw(img)
    f_title = _load_font(font_path, 44)
    f_axis = _load_font(font_path, 32)
    f_tick = _load_font(font_path, 28)
    f_val = _load_font(font_path, 24)

    left, right, top, bottom = 190, W - 80, 130, H - 170
    plot_w, plot_h = right - left, bottom - top

    if data.get('title'):
        draw.text((W / 2, 52), str(data['title']), font=f_title, fill='#111111', anchor='mm')

    all_vals = []
    for s in series:
        yerr = s.get('yerr') or []
        for idx_v, v in enumerate(s['values']):
            err = float(yerr[idx_v]) if idx_v < len(yerr) and yerr[idx_v] is not None else 0.0
            all_vals.extend([v - err, v + err])

    if data.get('ylim') and isinstance(data['ylim'], list) and len(data['ylim']) == 2:
        y_lo, y_hi, ticks = _nice_ticks(float(data['ylim'][0]), float(data['ylim'][1]))
    else:
        raw_lo = 0.0 if kind in ('bar', 'grouped_bar') and min(all_vals) >= 0 else min(all_vals)
        raw_hi = max(all_vals) * 1.12 if max(all_vals) > 0 else max(all_vals) + 1.0
        y_lo, y_hi, ticks = _nice_ticks(raw_lo, raw_hi)

    def y_px(v: float) -> float:
        return bottom - (v - y_lo) / max(y_hi - y_lo, 1e-9) * plot_h

    show_grid = data.get('grid', True)
    for tv in ticks:
        yp = y_px(tv)
        if show_grid:
            draw.line([(left, yp), (right, yp)], fill='#E0E4E8', width=2)
        draw.line([(left - 10, yp), (left, yp)], fill='#222222', width=3)
        draw.text((left - 22, yp), _fmt_num(tv), font=f_tick, fill='#222222', anchor='rm')

    draw.line([(left, top), (left, bottom), (right, bottom)], fill='#222222', width=4)
    if data.get('ylabel'):
        draw.text((left - 18, top - 34), str(data['ylabel']), font=f_axis, fill='#111111', anchor='lm')
    if data.get('xlabel'):
        draw.text(((left + right) / 2, H - 52), str(data['xlabel']), font=f_axis, fill='#111111', anchor='mm')

    n_ser = len(series)
    show_vals = data.get('value_labels', True)

    if kind == 'scatter':
        all_xs = [float(x) for s in series for x in (s.get('x') or list(range(len(s['values']))))]
        x_lo, x_hi, x_ticks = _nice_ticks(min(all_xs), max(all_xs))
        for xt in x_ticks:
            xp = left + (xt - x_lo) / max(x_hi - x_lo, 1e-9) * plot_w
            draw.line([(xp, bottom), (xp, bottom + 10)], fill='#222222', width=3)
            draw.text((xp, bottom + 36), _fmt_num(xt), font=f_tick, fill='#222222', anchor='mt')
        for si, s in enumerate(series):
            color = PALETTE[si % len(PALETTE)]
            xs = s.get('x') or list(range(len(s['values'])))
            for xv, yv in zip(xs, s['values']):
                px = left + (float(xv) - x_lo) / max(x_hi - x_lo, 1e-9) * plot_w
                py = y_px(float(yv))
                r = 10
                if si % 3 == 0:
                    draw.ellipse([(px - r, py - r), (px + r, py + r)], fill=color, outline='#1A1A1A', width=2)
                elif si % 3 == 1:
                    draw.rectangle([(px - r, py - r), (px + r, py + r)], fill=color, outline='#1A1A1A', width=2)
                else:
                    draw.polygon([(px, py - r - 2), (px - r, py + r), (px + r, py + r)], fill=color, outline='#1A1A1A')
    else:
        n_cat = len(categories)
        step_x = plot_w / n_cat
        for ci, cat in enumerate(categories):
            cx = left + (ci + 0.5) * step_x
            draw.line([(cx, bottom), (cx, bottom + 10)], fill='#222222', width=3)
            draw.text((cx, bottom + 36), cat, font=f_tick, fill='#222222', anchor='mt')

        if kind in ('bar', 'grouped_bar'):
            group_w = step_x * 0.68
            bar_w = group_w / n_ser
            base_y = y_px(max(0.0, y_lo))
            for si, s in enumerate(series):
                color = PALETTE[si % len(PALETTE)]
                yerr = s.get('yerr') or []
                for ci, val in enumerate(s['values']):
                    cx = left + (ci + 0.5) * step_x
                    x0 = cx - group_w / 2 + si * bar_w + 4
                    x1 = x0 + bar_w - 8
                    yv = y_px(val)
                    y0, y1 = min(base_y, yv), max(base_y, yv)
                    draw.rectangle([(x0, y0), (x1, y1)], fill=color, outline='#1A1A1A', width=2)
                    if n_ser > 1:
                        _draw_pillow_hatch(draw, x0, y0, x1, y1, si)
                    err = float(yerr[ci]) if ci < len(yerr) and yerr[ci] is not None else 0.0
                    top_anchor = y0
                    if err > 0:
                        mx = (x0 + x1) / 2
                        ey_hi, ey_lo = y_px(val + err), y_px(val - err)
                        draw.line([(mx, ey_hi), (mx, ey_lo)], fill='#111111', width=3)
                        draw.line([(mx - 10, ey_hi), (mx + 10, ey_hi)], fill='#111111', width=3)
                        draw.line([(mx - 10, ey_lo), (mx + 10, ey_lo)], fill='#111111', width=3)
                        top_anchor = min(y0, ey_hi)
                    if show_vals:
                        draw.text(((x0 + x1) / 2, top_anchor - 12), _fmt_num(val), font=f_val, fill='#111111', anchor='mb')
        elif kind == 'box':
            box_w = min(140.0, step_x * 0.45)
            for si, s in enumerate(series):
                vals = sorted(float(v) for v in s['values'])
                q1 = statistics.quantiles(vals, n=4)[0] if len(vals) >= 4 else vals[0]
                med = statistics.median(vals)
                q3 = statistics.quantiles(vals, n=4)[2] if len(vals) >= 4 else vals[-1]
                vmin, vmax = vals[0], vals[-1]
                cx = left + (si + 0.5) * step_x
                color = PALETTE[si % len(PALETTE)]
                draw.line([(cx, y_px(vmax)), (cx, y_px(q3))], fill='#1A1A1A', width=3)
                draw.line([(cx, y_px(q1)), (cx, y_px(vmin))], fill='#1A1A1A', width=3)
                draw.line([(cx - box_w * 0.3, y_px(vmax)), (cx + box_w * 0.3, y_px(vmax))], fill='#1A1A1A', width=3)
                draw.line([(cx - box_w * 0.3, y_px(vmin)), (cx + box_w * 0.3, y_px(vmin))], fill='#1A1A1A', width=3)
                draw.rectangle([(cx - box_w / 2, y_px(q3)), (cx + box_w / 2, y_px(q1))], fill=color, outline='#1A1A1A', width=3)
                draw.line([(cx - box_w / 2, y_px(med)), (cx + box_w / 2, y_px(med))], fill='#FFFFFF', width=4)
        else:
            for si, s in enumerate(series):
                color = PALETTE[si % len(PALETTE)]
                yerr = s.get('yerr') or []
                pts = [(left + (ci + 0.5) * step_x, y_px(val)) for ci, val in enumerate(s['values'])]
                if len(pts) > 1:
                    draw.line(pts, fill=color, width=5)
                for ci, (px, py) in enumerate(pts):
                    err = float(yerr[ci]) if ci < len(yerr) and yerr[ci] is not None else 0.0
                    if err > 0:
                        ey_hi, ey_lo = y_px(s['values'][ci] + err), y_px(s['values'][ci] - err)
                        draw.line([(px, ey_hi), (px, ey_lo)], fill=color, width=3)
                        draw.line([(px - 8, ey_hi), (px + 8, ey_hi)], fill=color, width=3)
                        draw.line([(px - 8, ey_lo), (px + 8, ey_lo)], fill=color, width=3)
                    r = 10
                    shape = si % 4
                    if shape == 0:
                        draw.ellipse([(px - r, py - r), (px + r, py + r)], fill=color, outline='white', width=2)
                    elif shape == 1:
                        draw.rectangle([(px - r, py - r), (px + r, py + r)], fill=color, outline='white', width=2)
                    elif shape == 2:
                        draw.polygon([(px, py - r - 2), (px - r, py + r), (px + r, py + r)], fill=color, outline='white')
                    else:
                        draw.polygon([(px, py - r - 2), (px + r + 2, py), (px, py + r + 2), (px - r - 2, py)], fill=color, outline='white')
                    if show_vals:
                        draw.text((px, py - 18), _fmt_num(s['values'][ci]), font=f_val, fill='#111111', anchor='mb')

    if kind != 'box' and (n_ser > 1 or (series[0].get('name') and kind != 'bar')):
        lx = right
        ly = top - 34
        for si in range(n_ser - 1, -1, -1):
            name = str(series[si].get('name') or f'序列{si + 1}')
            color = PALETTE[si % len(PALETTE)]
            tw = draw.textlength(name, font=f_tick)
            lx -= tw
            draw.text((lx, ly), name, font=f_tick, fill='#222222', anchor='lm')
            lx -= 38
            draw.rectangle([(lx, ly - 11), (lx + 26, ly + 11)], fill=color, outline='#1A1A1A', width=1)
            lx -= 32

    out.mkdir(parents=True, exist_ok=True)
    target = out / 'chart.png'
    img.save(target, dpi=(300, 300))
    return target


def _build_er_svg(data: dict[str, Any]) -> tuple[str, int, int]:
    """Generate clean academic Entity-Relationship (E-R) SVG diagram."""
    entities = data.get('entities') or []
    relations = data.get('relations') or []
    if not entities:
        raise ValueError('er 图须提供非空 entities 数组')

    cols = min(3, max(1, math.ceil(math.sqrt(len(entities)))))
    card_w = 240
    row_h = 26
    hdr_h = 34
    gap_x = 90
    gap_y = 75
    pad = 40

    # Measure height per entity
    cards: dict[str, dict[str, Any]] = {}
    grid_rows: list[list[dict[str, Any]]] = [entities[i:i + cols] for i in range(0, len(entities), cols)]
    y_cursor = pad + (36 if data.get('title') else 0)
    max_x = 0
    for r_items in grid_rows:
        max_h = 0
        for c_idx, ent in enumerate(r_items):
            eid = str(ent.get('id') or ent.get('name'))
            fields = ent.get('fields') or []
            h = hdr_h + max(1, len(fields)) * row_h + 10
            x = pad + c_idx * (card_w + gap_x)
            cards[eid] = {'x': x, 'y': y_cursor, 'w': card_w, 'h': h, 'ent': ent}
            max_h = max(max_h, h)
            max_x = max(max_x, x + card_w)
        y_cursor += max_h + gap_y

    svg_w = max_x + pad
    svg_h = y_cursor - gap_y + pad + 10
    parts = [
        f'<svg xmlns="http://www.w3.org/2000/svg" width="{svg_w}" height="{svg_h}" viewBox="0 0 {svg_w} {svg_h}">',
        '<defs><marker id="er-arrow" viewBox="0 0 10 10" refX="9" refY="5" markerWidth="7" markerHeight="7" orient="auto-start-reverse">'
        '<path d="M 0 1 L 10 5 L 0 9 z" fill="#334155"/></marker></defs>',
        f'<rect width="{svg_w}" height="{svg_h}" fill="#FFFFFF"/>',
    ]
    if data.get('title'):
        parts.append(f'<text x="{svg_w/2}" y="28" text-anchor="middle" font-size="18" font-weight="bold" fill="#0F172A">{_esc(data["title"])}</text>')

    # Draw relations first (behind cards) with orthogonal routing
    for idx, rel in enumerate(relations):
        src = str(rel.get('from') or rel.get('source', ''))
        dst = str(rel.get('to') or rel.get('target', ''))
        if src not in cards or dst not in cards:
            continue
        a, b = cards[src], cards[dst]
        ax, ay = a['x'] + a['w'] / 2, a['y'] + a['h'] / 2
        bx, by = b['x'] + b['w'] / 2, b['y'] + b['h'] / 2
        if abs(ay - by) < 40:
            # Horizontal neighbors
            sx = a['x'] + a['w'] if bx > ax else a['x']
            ex = b['x'] if bx > ax else b['x'] + b['w']
            sy = ay
            ey = by
            mid_x = (sx + ex) / 2
            path_d = f'M {sx} {sy} L {mid_x} {sy} L {mid_x} {ey} L {ex} {ey}'
            lx, ly = mid_x, (sy + ey) / 2 - 8
        else:
            sx, sy = ax, (a['y'] + a['h'] if by > ay else a['y'])
            ex, ey = bx, (b['y'] if by > ay else b['y'] + b['h'])
            mid_y = (sy + ey) / 2 + (idx % 3 - 1) * 10
            path_d = f'M {sx} {sy} L {sx} {mid_y} L {ex} {mid_y} L {ex} {ey}'
            lx, ly = (sx + ex) / 2, mid_y - 6
        parts.append(f'<path d="{path_d}" fill="none" stroke="#334155" stroke-width="1.8" marker-end="url(#er-arrow)"/>')
        lbl = ' '.join(x for x in (str(rel.get('cardinality', '')), str(rel.get('label', ''))) if x).strip()
        if lbl:
            tw = max(44, len(lbl) * 10 + 14)
            parts.append(f'<rect x="{lx - tw/2}" y="{ly - 13}" width="{tw}" height="20" rx="4" fill="#FFFFFF" stroke="#CBD5E1" stroke-width="0.8"/>')
            parts.append(f'<text x="{lx}" y="{ly + 1}" text-anchor="middle" font-size="11" fill="#1E293B">{_esc(lbl)}</text>')

    # Draw entity cards
    for c in cards.values():
        x, y, w, h = c['x'], c['y'], c['w'], c['h']
        ent = c['ent']
        name = str(ent.get('name') or ent.get('id'))
        parts.append(f'<rect x="{x}" y="{y}" width="{w}" height="{h}" rx="6" fill="#FFFFFF" stroke="#1F4E79" stroke-width="1.8"/>')
        parts.append(f'<rect x="{x}" y="{y}" width="{w}" height="{hdr_h}" rx="6" fill="#1F4E79"/>')
        parts.append(f'<rect x="{x}" y="{y + hdr_h - 6}" width="{w}" height="6" fill="#1F4E79"/>')
        parts.append(f'<text x="{x + w/2}" y="{y + 22}" text-anchor="middle" font-size="14" font-weight="bold" fill="#FFFFFF">{_esc(name)}</text>')
        for fi, field in enumerate(ent.get('fields') or []):
            fy = y + hdr_h + 20 + fi * row_h
            if isinstance(field, dict):
                fname = str(field.get('name', ''))
                ftype = str(field.get('type', ''))
                badge = 'PK' if field.get('pk') else ('FK' if field.get('fk') else '')
            else:
                fname, ftype, badge = str(field), '', ''
            if badge:
                bc = '#B45309' if badge == 'PK' else '#1D4ED8'
                parts.append(f'<rect x="{x + 8}" y="{fy - 12}" width="24" height="15" rx="3" fill="{bc}"/>')
                parts.append(f'<text x="{x + 20}" y="{fy - 1}" text-anchor="middle" font-size="9" font-weight="bold" fill="#FFFFFF">{badge}</text>')
                tx = x + 38
            else:
                tx = x + 12
            parts.append(f'<text x="{tx}" y="{fy}" font-size="12" fill="#0F172A">{_esc(fname)}</text>')
            if ftype:
                parts.append(f'<text x="{x + w - 10}" y="{fy}" text-anchor="end" font-size="11" fill="#64748B">{_esc(ftype)}</text>')
            if fi < len(ent.get('fields') or []) - 1:
                parts.append(f'<line x1="{x + 6}" y1="{fy + 7}" x2="{x + w - 6}" y2="{fy + 7}" stroke="#E2E8F0" stroke-width="1"/>')

    parts.append('</svg>')
    return ''.join(parts), int(svg_w), int(svg_h)


def _build_graph_svg(data: dict[str, Any], kind: str = 'flow') -> tuple[str, int, int]:
    """Generate clean academic Flowchart / State Machine / Call Graph SVG with orthogonal edges."""
    nodes = data.get('nodes') or []
    edges = data.get('edges') or []
    if not nodes:
        raise ValueError(f'{kind} 图须提供非空 nodes 数组')

    # Normalize nodes
    norm_nodes: list[dict[str, Any]] = []
    node_ids: list[str] = []
    for n in nodes:
        if isinstance(n, (list, tuple)) and len(n) >= 2:
            nid, label, shape = str(n[0]), str(n[1]), (str(n[2]) if len(n) >= 3 else 'box')
        elif isinstance(n, dict):
            nid = str(n.get('id', ''))
            label = str(n.get('label', nid))
            shape = str(n.get('shape', 'state' if kind == 'state' else 'box'))
        else:
            raise ValueError('节点须为 [id, label] 或 {id, label, shape}')
        norm_nodes.append({'id': nid, 'label': label, 'shape': shape})
        node_ids.append(nid)

    # Topological layering (gracefully handles cycles/back-edges!)
    id_set = set(node_ids)
    indeg = {nid: 0 for nid in node_ids}
    adj: dict[str, list[str]] = {nid: [] for nid in node_ids}
    norm_edges: list[tuple[str, str, str]] = []
    for e in edges:
        if isinstance(e, (list, tuple)) and len(e) >= 2:
            a, b, lbl = str(e[0]), str(e[1]), (str(e[2]) if len(e) >= 3 else '')
        elif isinstance(e, dict):
            a, b, lbl = str(e.get('from') or e.get('source', '')), str(e.get('to') or e.get('target', '')), str(e.get('label', ''))
        else:
            continue
        if a in id_set and b in id_set:
            norm_edges.append((a, b, lbl))
            adj[a].append(b)
            indeg[b] += 1

    # Assign layer indices via BFS from roots, breaking cycles cleanly
    layer_of: dict[str, int] = {}
    queue = [nid for nid in node_ids if indeg[nid] == 0] or [node_ids[0]]
    for q in queue:
        layer_of[q] = 0
    idx_q = 0
    while idx_q < len(queue):
        cur = queue[idx_q]
        idx_q += 1
        for nxt in adj[cur]:
            if nxt not in layer_of:
                layer_of[nxt] = layer_of[cur] + 1
                queue.append(nxt)
    for nid in node_ids:
        if nid not in layer_of:
            layer_of[nid] = (max(layer_of.values()) + 1) if layer_of else 0

    layers_map: dict[int, list[dict[str, Any]]] = {}
    for nd in norm_nodes:
        layers_map.setdefault(layer_of[nd['id']], []).append(nd)
    ordered_layers = [layers_map[k] for k in sorted(layers_map)]

    horiz = str(data.get('direction', 'TB')).upper() in ('LR', 'RL')
    node_w, node_h = 180, 56
    gap_x, gap_y = 70, 72
    pad_x, pad_y = 95, 55
    title_h = 36 if data.get('title') else 0

    pos: dict[str, tuple[float, float, dict[str, Any]]] = {}
    if horiz:
        max_rows = max(len(ly) for ly in ordered_layers)
        svg_w = pad_x * 2 + len(ordered_layers) * node_w + max(0, len(ordered_layers) - 1) * gap_x
        svg_h = title_h + pad_y * 2 + max_rows * node_h + max(0, max_rows - 1) * gap_y
        for li, ly in enumerate(ordered_layers):
            cx = pad_x + li * (node_w + gap_x) + node_w / 2
            span_h = len(ly) * node_h + (len(ly) - 1) * gap_y
            y_start = title_h + (svg_h - title_h - span_h) / 2
            for j, nd in enumerate(ly):
                cy = y_start + j * (node_h + gap_y) + node_h / 2
                pos[nd['id']] = (cx, cy, nd)
    else:
        max_cols = max(len(ly) for ly in ordered_layers)
        svg_w = pad_x * 2 + max_cols * node_w + max(0, max_cols - 1) * gap_x
        svg_h = title_h + pad_y * 2 + len(ordered_layers) * node_h + max(0, len(ordered_layers) - 1) * gap_y
        for li, ly in enumerate(ordered_layers):
            cy = title_h + pad_y + li * (node_h + gap_y) + node_h / 2
            span_w = len(ly) * node_w + (len(ly) - 1) * gap_x
            x_start = (svg_w - span_w) / 2
            for j, nd in enumerate(ly):
                cx = x_start + j * (node_w + gap_x) + node_w / 2
                pos[nd['id']] = (cx, cy, nd)

    parts = [
        f'<svg xmlns="http://www.w3.org/2000/svg" width="{int(svg_w)}" height="{int(svg_h)}" viewBox="0 0 {int(svg_w)} {int(svg_h)}">',
        '<defs><marker id="g-arrow" viewBox="0 0 10 10" refX="9" refY="5" markerWidth="7" markerHeight="7" orient="auto">'
        '<path d="M 0 1 L 10 5 L 0 9 z" fill="#253C53"/></marker></defs>',
        f'<rect width="{int(svg_w)}" height="{int(svg_h)}" fill="#FFFFFF"/>',
    ]
    if data.get('title'):
        parts.append(f'<text x="{svg_w/2}" y="30" text-anchor="middle" font-size="18" font-weight="bold" fill="#0F172A">{_esc(data["title"])}</text>')

    # Draw edges with orthogonal routing (handling back-edges along side lane)
    back_lane = 0
    for a, b, lbl in norm_edges:
        ax, ay, _ = pos[a]
        bx, by, _ = pos[b]
        is_back = (layer_of[b] <= layer_of[a])
        if is_back:
            back_lane += 1
            if horiz:
                lane_y = svg_h - 22 - (back_lane - 1) * 18
                path_d = f'M {ax} {ay + node_h/2} L {ax} {lane_y} L {bx} {lane_y} L {bx} {by + node_h/2}'
                lx, ly = (ax + bx) / 2, lane_y - 6
            else:
                lane_x = svg_w - 28 - (back_lane - 1) * 20
                path_d = f'M {ax + node_w/2} {ay} L {lane_x} {ay} L {lane_x} {by} L {bx + node_w/2} {by}'
                lx, ly = lane_x - 8, (ay + by) / 2
            dash = ' stroke-dasharray="6,4"'
        elif horiz:
            sx, sy = ax + node_w / 2, ay
            ex, ey = bx - node_w / 2, by
            mx = (sx + ex) / 2
            path_d = f'M {sx} {sy} L {mx} {sy} L {mx} {ey} L {ex} {ey}'
            lx, ly = mx, (sy + ey) / 2 - 8
            dash = ''
        else:
            sx, sy = ax, ay + node_h / 2
            ex, ey = bx, by - node_h / 2
            my = (sy + ey) / 2
            path_d = f'M {sx} {sy} L {sx} {my} L {ex} {my} L {ex} {ey}'
            lx, ly = (sx + ex) / 2, my - 7
            dash = ''
        parts.append(f'<path d="{path_d}" fill="none" stroke="#253C53" stroke-width="1.8"{dash} marker-end="url(#g-arrow)"/>')
        if lbl:
            tw = max(36, len(lbl) * 11 + 12)
            parts.append(f'<rect x="{lx - tw/2}" y="{ly - 12}" width="{tw}" height="18" rx="3" fill="#FFFFFF" stroke="#E2E8F0" stroke-width="0.6"/>')
            parts.append(f'<text x="{lx}" y="{ly + 1}" text-anchor="middle" font-size="11" fill="#1E293B">{_esc(lbl)}</text>')

    # Draw nodes by shape
    for cx, cy, nd in pos.values():
        x0, y0 = cx - node_w / 2, cy - node_h / 2
        shape = nd['shape']
        fill, stroke = '#F3F6F9', '#253C53'
        if shape in ('start', 'end', 'pill'):
            fill = '#EBF5FB' if shape == 'start' else '#F0FDF4'
            parts.append(f'<rect x="{x0}" y="{y0}" width="{node_w}" height="{node_h}" rx="28" fill="{fill}" stroke="{stroke}" stroke-width="2"/>')
        elif shape == 'decision':
            fill = '#FEFCE8'
            pts = f'{cx},{y0 - 4} {x0 + node_w + 6},{cy} {cx},{y0 + node_h + 4} {x0 - 6},{cy}'
            parts.append(f'<polygon points="{pts}" fill="{fill}" stroke="#A16207" stroke-width="2"/>')
        elif shape == 'db':
            fill = '#F0F9FF'
            parts.append(f'<rect x="{x0}" y="{y0 + 7}" width="{node_w}" height="{node_h - 14}" fill="{fill}" stroke="{stroke}" stroke-width="2"/>')
            parts.append(f'<ellipse cx="{cx}" cy="{y0 + 7}" rx="{node_w/2}" ry="7" fill="#DBEAFE" stroke="{stroke}" stroke-width="2"/>')
            parts.append(f'<path d="M {x0} {y0 + node_h - 7} A {node_w/2} 7 0 0 0 {x0 + node_w} {y0 + node_h - 7}" fill="{fill}" stroke="{stroke}" stroke-width="2"/>')
        else:
            rx = 16 if shape == 'state' else 8
            parts.append(f'<rect x="{x0}" y="{y0}" width="{node_w}" height="{node_h}" rx="{rx}" fill="{fill}" stroke="{stroke}" stroke-width="2"/>')

        lines = nd['label'].splitlines() or [nd['label']]
        start_y = cy - (len(lines) - 1) * 9 + 4
        for idx_l, ln in enumerate(lines):
            parts.append(f'<text x="{cx}" y="{start_y + idx_l * 18}" text-anchor="middle" font-size="13" fill="#0F172A">{_esc(ln)}</text>')

    parts.append('</svg>')
    return ''.join(parts), int(svg_w), int(svg_h)


def _parse_mermaid_to_spec(mmd_text: str) -> dict[str, Any]:
    """Offline lightweight Mermaid parser converting flowchart/sequence/ER/state/class into internal SVG specs."""
    lines = [ln.strip() for ln in mmd_text.splitlines() if ln.strip() and not ln.strip().startswith('%%')]
    if not lines:
        raise ValueError('Mermaid 内容为空')
    header = lines[0]

    if re.match(r'^(?:flowchart|graph)\b', header, re.I):
        m_dir = re.search(r'\b(TB|TD|LR|RL|BT)\b', header, re.I)
        direction = (m_dir.group(1).upper() if m_dir else 'TB')
        nodes_map: dict[str, dict[str, Any]] = {}
        edges: list[dict[str, str]] = []

        def _reg_node(token: str) -> str:
            token = token.strip()
            for pat, shape in (
                (r'^([A-Za-z0-9_]+)\(\[([^\]]+)\]\)$', 'start'),
                (r'^([A-Za-z0-9_]+)\(\(([^)]+)\)\)$', 'start'),
                (r'^([A-Za-z0-9_]+)\[\(([^)]+)\)\]$', 'db'),
                (r'^([A-Za-z0-9_]+)\{([^}]+)\}$', 'decision'),
                (r'^([A-Za-z0-9_]+)\(([^)]+)\)$', 'state'),
                (r'^([A-Za-z0-9_]+)\[([^\]]+)\]$', 'box'),
            ):
                m = re.match(pat, token)
                if m:
                    nid, lbl = m.group(1), m.group(2).strip('"\'')
                    nodes_map[nid] = {'id': nid, 'label': lbl, 'shape': shape}
                    return nid
            nid = re.sub(r'[^A-Za-z0-9_]', '_', token) or 'n'
            nodes_map.setdefault(nid, {'id': nid, 'label': token, 'shape': 'box'})
            return nid

        for ln in lines[1:]:
            if ln.startswith(('subgraph', 'end', 'style ', 'classDef ', 'class ')):
                continue
            em = re.match(r'^(.+?)\s*(?:-->|-\.->|==>)(?:\|([^|]+)\|)?\s*(.+)$', ln)
            if em:
                a = _reg_node(em.group(1))
                b = _reg_node(em.group(3))
                edges.append({'from': a, 'to': b, 'label': (em.group(2) or '').strip()})
            else:
                _reg_node(ln)
        return {'type': 'flow', 'direction': direction, 'nodes': list(nodes_map.values()), 'edges': edges}

    if re.match(r'^erDiagram\b', header, re.I):
        entities: dict[str, dict[str, Any]] = {}
        relations: list[dict[str, str]] = []
        cur_ent: str | None = None
        for ln in lines[1:]:
            if cur_ent:
                if ln == '}':
                    cur_ent = None
                    continue
                parts = ln.split()
                if len(parts) >= 2:
                    ftype, fname = parts[0], parts[1]
                    rest = ' '.join(parts[2:]).upper()
                    entities[cur_ent]['fields'].append({'name': fname, 'type': ftype, 'pk': 'PK' in rest, 'fk': 'FK' in rest})
                continue
            m_ent = re.match(r'^([A-Za-z0-9_\u4e00-\u9fff]+)\s*\{$', ln)
            if m_ent:
                cur_ent = m_ent.group(1)
                entities.setdefault(cur_ent, {'id': cur_ent, 'name': cur_ent, 'fields': []})
                continue
            m_rel = re.match(r'^([A-Za-z0-9_\u4e00-\u9fff]+)\s+([|o}{.-]+)\s+([A-Za-z0-9_\u4e00-\u9fff]+)\s*:\s*(.*)$', ln)
            if m_rel:
                a, sym, b, lbl = m_rel.groups()
                entities.setdefault(a, {'id': a, 'name': a, 'fields': []})
                entities.setdefault(b, {'id': b, 'name': b, 'fields': []})
                card = 'N:M' if ('}' in sym and '{' in sym) else ('1:N' if ('{' in sym or '}' in sym) else '1:1')
                relations.append({'from': a, 'to': b, 'cardinality': card, 'label': lbl.strip('"\'')})
        return {'type': 'er', 'entities': list(entities.values()), 'relations': relations}

    if re.match(r'^stateDiagram', header, re.I):
        nodes_map = {}
        edges = []
        for ln in lines[1:]:
            m = re.match(r'^(.+?)\s*-->\s*([^:]+)(?::\s*(.*))?$', ln)
            if m:
                raw_a, raw_b, lbl = m.group(1).strip(), m.group(2).strip(), (m.group(3) or '').strip()
                a = '__start__' if raw_a == '[*]' else raw_a
                b = '__end__' if raw_b == '[*]' else raw_b
                nodes_map.setdefault(a, {'id': a, 'label': '开始' if a == '__start__' else a, 'shape': 'start' if a == '__start__' else 'state'})
                nodes_map.setdefault(b, {'id': b, 'label': '结束' if b == '__end__' else b, 'shape': 'end' if b == '__end__' else 'state'})
                edges.append({'from': a, 'to': b, 'label': lbl})
        return {'type': 'state', 'nodes': list(nodes_map.values()), 'edges': edges}

    if re.match(r'^sequenceDiagram\b', header, re.I):
        actors: list[str] = []
        msgs: list[tuple[str, str, str, bool]] = []
        for ln in lines[1:]:
            mp = re.match(r'^(?:participant|actor)\s+([A-Za-z0-9_\u4e00-\u9fff]+)(?:\s+as\s+(.+))?$', ln, re.I)
            if mp:
                name = (mp.group(2) or mp.group(1)).strip()
                if name not in actors:
                    actors.append(name)
                continue
            mm = re.match(r'^([^-\s]+)\s*(--?>>?)\s*([^:\s]+)\s*:\s*(.*)$', ln)
            if mm:
                a, arrow, b, lbl = mm.groups()
                for x in (a, b):
                    if x not in actors:
                        actors.append(x)
                msgs.append((a, b, lbl.strip(), arrow.startswith('--')))
        return {'type': 'sequence', 'actors': actors, 'messages': msgs}

    raise ValueError(f'暂不支持该 Mermaid 图类型: {header}')


def _build_sequence_svg(data: dict[str, Any]) -> tuple[str, int, int]:
    actors = data.get('actors') or []
    msgs = data.get('messages') or []
    if not actors:
        raise ValueError('sequence 图缺少参与者')
    col_w = 210
    pad = 50
    svg_w = pad * 2 + max(1, len(actors)) * col_w
    svg_h = 120 + max(1, len(msgs)) * 54 + 60
    xs = {a: pad + (i + 0.5) * col_w for i, a in enumerate(actors)}
    parts = [
        f'<svg xmlns="http://www.w3.org/2000/svg" width="{int(svg_w)}" height="{int(svg_h)}" viewBox="0 0 {int(svg_w)} {int(svg_h)}">',
        '<defs><marker id="seq-arrow" viewBox="0 0 10 10" refX="9" refY="5" markerWidth="7" markerHeight="7" orient="auto">'
        '<path d="M 0 1 L 10 5 L 0 9 z" fill="#1F4E79"/></marker></defs>',
        f'<rect width="{int(svg_w)}" height="{int(svg_h)}" fill="#FFFFFF"/>',
    ]
    for a, cx in xs.items():
        parts.append(f'<line x1="{cx}" y1="74" x2="{cx}" y2="{svg_h - 45}" stroke="#94A3B8" stroke-width="1.5" stroke-dasharray="6,5"/>')
        parts.append(f'<rect x="{cx - 72}" y="30" width="144" height="40" rx="6" fill="#1F4E79"/>')
        parts.append(f'<text x="{cx}" y="55" text-anchor="middle" font-size="13" font-weight="bold" fill="#FFFFFF">{_esc(a)}</text>')
        parts.append(f'<rect x="{cx - 72}" y="{svg_h - 45}" width="144" height="34" rx="6" fill="#F1F5F9" stroke="#1F4E79" stroke-width="1.5"/>')
        parts.append(f'<text x="{cx}" y="{svg_h - 23}" text-anchor="middle" font-size="12" fill="#0F172A">{_esc(a)}</text>')
    for idx, (a, b, lbl, dashed) in enumerate(msgs):
        y = 115 + idx * 54
        x1, x2 = xs[a], xs[b]
        d_attr = ' stroke-dasharray="6,4"' if dashed else ''
        parts.append(f'<line x1="{x1}" y1="{y}" x2="{x2}" y2="{y}" stroke="#1F4E79" stroke-width="1.8"{d_attr} marker-end="url(#seq-arrow)"/>')
        parts.append(f'<text x="{(x1 + x2)/2}" y="{y - 8}" text-anchor="middle" font-size="12" fill="#0F172A">{_esc(lbl)}</text>')
    parts.append('</svg>')
    return ''.join(parts), int(svg_w), int(svg_h)


def _render_svg_fallback_pillow(data: dict[str, Any], out: Path, font_path: Path | None, stem: str = 'diagram') -> Path:
    """Tier 3 Pillow fallback for graph/ER diagrams when Chrome/Edge browser is unavailable."""
    out.mkdir(parents=True, exist_ok=True)
    font = _load_font(font_path, 28)
    items = data.get('entities') or data.get('nodes') or data.get('actors') or []
    w, h = 1400, max(600, 140 + len(items) * 100)
    img = Image.new('RGB', (w, h), 'white')
    draw = ImageDraw.Draw(img)
    title = str(data.get('title') or f'学术示意图（{data.get("type", "diagram")}）')
    draw.text((w / 2, 46), title, font=font, fill='#0F172A', anchor='mm')
    for idx, it in enumerate(items):
        y = 110 + idx * 92
        label = str(it.get('name') or it.get('label') or it.get('id')) if isinstance(it, dict) else str(it)
        draw.rounded_rectangle([(120, y), (w - 120, y + 66)], radius=12, fill='#F3F6F9', outline='#1F4E79', width=3)
        draw.text((w / 2, y + 33), label, font=font, fill='#0F172A', anchor='mm')
    target = out / f'{stem}.png'
    img.save(target, dpi=(300, 300))
    return target


def _emit_svg_and_png(svg_str: str, w: int, h: int, out: Path, *, stem: str = 'diagram', fallback_data: dict[str, Any] | None = None, font_path: Path | None = None) -> dict[str, Any]:
    out.mkdir(parents=True, exist_ok=True)
    svg_path = out / f'{stem}.svg'
    svg_path.write_text(svg_str, encoding='utf-8')
    png_path = out / f'{stem}.png'
    if _rasterize_svg_via_cdp(svg_str, png_path, width=w, height=h, scale=2.0):
        return {'ok': True, 'tier': 1, 'backend': 'svg+cdp', 'svg': str(svg_path), 'png': str(png_path)}
    if fallback_data is not None:
        _render_svg_fallback_pillow(fallback_data, out, font_path, stem=stem)
        return {'ok': True, 'tier': 3, 'backend': 'svg+pillow-fallback', 'svg': str(svg_path), 'png': str(png_path)}
    return {'ok': True, 'tier': 4, 'backend': 'svg-only', 'svg': str(svg_path), 'png': None}


def build_layers(data: dict[str, Any], out: Path, font_path: Path | None = None) -> dict[str, Any]:
    """Build layered system architecture diagram (.drawio + 300 DPI PNG)."""
    layers = data.get('layers')
    if not isinstance(layers, list) or not 1 <= len(layers) <= 8 or not all(isinstance(row, list) and 1 <= len(row) <= 5 for row in layers):
        raise ValueError('请提供 1～8 层、每层 1～5 个节点的 layers 结构，复杂图请拆分')
    family = _load_font(font_path, 42)
    edge_font = _load_font(font_path, 28)
    width = max(map(len, layers)) * 300
    h = len(layers) * 170
    img = Image.new('RGB', (width * 3, h * 3), 'white')
    draw = ImageDraw.Draw(img)
    mx = ET.Element('mxfile')
    diagram = ET.SubElement(mx, 'diagram', name='系统设计', id='system')
    root = ET.SubElement(ET.SubElement(diagram, 'mxGraphModel', grid='1', page='0'), 'root')

    def cell(**kw):
        return ET.SubElement(root, 'mxCell', **kw)

    cell(id='0')
    cell(id='1', parent='0')
    pos = {}
    for i, row in enumerate(layers):
        for j, node in enumerate(row):
            if not isinstance(node, list) or len(node) != 2:
                raise ValueError('每个节点须为 [id, label] 二元数组')
            name, label = str(node[0]).strip(), str(node[1]).strip()
            if name in pos or not name or not label:
                raise ValueError('节点 ID 重复或空白')
            if len(label.splitlines()) > 2 or any(family.getlength(line) > 687 for line in label.splitlines()):
                raise ValueError('节点文字过长，请精简或换行')
            x = round((j + 0.5) * width / len(row))
            y = 85 + i * 170
            pos[name] = (x, y, i)
            c = cell(
                id='v' + name,
                value=label,
                parent='1',
                vertex='1',
                style='rounded=1;whiteSpace=wrap;html=0;fillColor=#F3F6F9;strokeColor=#253C53;fontSize=14;',
            )
            ET.SubElement(c, 'mxGeometry', x=str(x - 125), y=str(y - 38), width='250', height='76', **{'as': 'geometry'})
            draw.rounded_rectangle(((x - 125) * 3, (y - 38) * 3, (x + 125) * 3, (y + 38) * 3), radius=25, fill='#F3F6F9', outline='#253C53', width=4)
            draw.multiline_text((x * 3, y * 3), label, font=family, anchor='mm', align='center', fill='#13293B', spacing=9)

    skip_idx = 0
    margin_pad = (
        110
        if any(
            pos[str(e[1]).strip()][2] > pos[str(e[0]).strip()][2] + 1
            for e in data.get('edges', [])
            if isinstance(e, list) and len(e) in (2, 3) and str(e[0]).strip() in pos and str(e[1]).strip() in pos
        )
        else 0
    )
    if margin_pad:
        new_w = (width + margin_pad * 2) * 3
        canvas = Image.new('RGB', (new_w, h * 3), 'white')
        canvas.paste(img, (margin_pad * 3, 0))
        img = canvas
        draw = ImageDraw.Draw(img)
    x_off = margin_pad
    for j, edge in enumerate(data.get('edges', [])):
        if not isinstance(edge, list) or len(edge) not in (2, 3):
            raise ValueError('每条连线须为 [source_id, target_id] 或 [source_id, target_id, label]')
        a, b = str(edge[0]).strip(), str(edge[1]).strip()
        elabel = str(edge[2]).strip() if len(edge) == 3 else ''
        if a not in pos or b not in pos:
            raise ValueError(f'连线引用了未定义节点: {a} -> {b}')
        x, y, i = pos[a]
        u, v, k = pos[b]
        if k <= i:
            raise ValueError('仅支持自上而下连线，回路或复杂关系用专用图源')
        is_skip = k > i + 1
        c = cell(
            id='e' + str(j),
            value=elabel,
            source='v' + a,
            target='v' + b,
            edge='1',
            parent='1',
            style=(
                'edgeStyle=orthogonalEdgeStyle;rounded=1;endArrow=block;exitX=1;exitY=0.5;entryX=1;entryY=0.5;strokeColor=#253C53;'
                if is_skip
                else 'endArrow=block;exitX=0.5;exitY=1;entryX=0.5;entryY=0;strokeColor=#253C53;'
            ),
        )
        ET.SubElement(c, 'mxGeometry', relative='1', **{'as': 'geometry'})
        if is_skip:
            side_right = u >= width / 2
            lane = (width + 38 + skip_idx * 26) if side_right else (-38 - skip_idx * 26)
            skip_idx += 1
            sx = (x + (125 if side_right else -125) + x_off) * 3
            sy = y * 3
            lx = (lane + x_off) * 3
            ex = (u + (125 if side_right else -125) + x_off) * 3
            ey = v * 3
            draw.line([(sx, sy), (lx, sy), (lx, ey), (ex, ey)], fill='#253C53', width=5, joint='curve')
            angle = math.atan2(0, ex - lx)
            draw.polygon([(ex, ey)] + [(ex - 30 * math.cos(angle + s), ey - 30 * math.sin(angle + s)) for s in (0.39, -0.39)], fill='#253C53')
            if elabel:
                mx_pt, my_pt = lx, (sy + ey) / 2
                tw = edge_font.getlength(elabel)
                draw.rectangle([(mx_pt - tw / 2 - 10, my_pt - 20), (mx_pt + tw / 2 + 10, my_pt + 20)], fill='white')
                draw.text((mx_pt, my_pt), elabel, font=edge_font, fill='#253C53', anchor='mm')
        else:
            start = (x + x_off) * 3, (y + 38) * 3
            end = (u + x_off) * 3, (v - 38) * 3
            angle = math.atan2(end[1] - start[1], end[0] - start[0])
            draw.line([start, end], fill='#253C53', width=5)
            draw.polygon([end] + [(end[0] - 30 * math.cos(angle + s), end[1] - 30 * math.sin(angle + s)) for s in (0.39, -0.39)], fill='#253C53')
            if elabel:
                mx_pt, my_pt = (start[0] + end[0]) / 2, (start[1] + end[1]) / 2
                tw = edge_font.getlength(elabel)
                draw.rectangle([(mx_pt - tw / 2 - 10, my_pt - 20), (mx_pt + tw / 2 + 10, my_pt + 20)], fill='white')
                draw.text((mx_pt, my_pt), elabel, font=edge_font, fill='#253C53', anchor='mm')

    out.mkdir(parents=True, exist_ok=True)
    drawio_path = out / 'diagram.drawio'
    png_path = out / 'diagram.png'
    ET.ElementTree(mx).write(drawio_path, encoding='utf-8', xml_declaration=True)
    img.save(png_path, dpi=(300, 300))
    return {'ok': True, 'tier': 3, 'backend': 'pillow+drawio', 'drawio': str(drawio_path), 'png': str(png_path)}


def build(data: dict[str, Any], out: Path, font: Path | None = None) -> dict[str, Any]:
    """Unified builder dispatching across all 6 academic diagram/chart types."""
    out = Path(out)
    font_path = Path(font) if font else find_cjk_font()

    if 'svg' in data:
        svg_str = str(data['svg'])
        mw = re.search(r'width=["\'](\d+)', svg_str)
        mh = re.search(r'height=["\'](\d+)', svg_str)
        return _emit_svg_and_png(svg_str, int(mw.group(1)) if mw else 1000, int(mh.group(1)) if mh else 640, out, stem='diagram')

    if 'mermaid' in data:
        parsed = _parse_mermaid_to_spec(str(data['mermaid']))
        if data.get('title') and 'title' not in parsed:
            parsed['title'] = data['title']
        return build(parsed, out, font_path)

    dtype = str(data.get('type', '')).lower()
    font_warn = None if (font_path and font_path.is_file()) else '未自动探测到中文字体，已降级使用默认字体；中文图元建议安装中文字体或显式传入字体路径'
    if 'chart' in data:
        target = build_chart(data, out, font_path)
        res = {'ok': True, 'backend': 'chart', 'png': str(target)}
        if font_warn:
            res['font_warning'] = font_warn
        return res

    if dtype == 'er' or 'entities' in data:
        svg_str, w, h = _build_er_svg(data)
        return _emit_svg_and_png(svg_str, w, h, out, stem='diagram', fallback_data=data, font_path=font_path)

    if dtype == 'sequence' or ('actors' in data and 'messages' in data):
        svg_str, w, h = _build_sequence_svg(data)
        return _emit_svg_and_png(svg_str, w, h, out, stem='diagram', fallback_data=data, font_path=font_path)

    if dtype in ('flow', 'state', 'callgraph') or 'nodes' in data:
        svg_str, w, h = _build_graph_svg(data, kind=dtype or 'flow')
        return _emit_svg_and_png(svg_str, w, h, out, stem='diagram', fallback_data=data, font_path=font_path)

    res = build_layers(data, out, font_path)
    if font_warn:
        res['font_warning'] = font_warn
    return res


def build_from_file(src: Path, out: Path, font: Path | None = None) -> dict[str, Any]:
    """Load ``.json``, ``.mmd`` (Mermaid), or ``.svg`` spec and build into ``out``."""
    src = Path(src)
    ext = src.suffix.lower()
    if ext == '.svg':
        return build({'svg': src.read_text('utf-8-sig')}, out, font)
    if ext in ('.mmd', '.mermaid'):
        return build({'mermaid': src.read_text('utf-8-sig')}, out, font)
    return build(json.loads(src.read_text('utf-8-sig')), out, font)


__all__ = [
    'CJK_FONT_CANDIDATES',
    'HATCHES',
    'PALETTE',
    'build',
    'build_chart',
    'build_from_file',
    'build_layers',
    'find_cjk_font',
]

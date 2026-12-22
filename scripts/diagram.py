"""Create editable layered architecture diagrams (.drawio + PNG) or print-safe academic charts (bar/grouped_bar/line PNG)."""
import argparse
import json
import math
from pathlib import Path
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

PALETTE = ('#1F4E79', '#2E8B57', '#C0504D', '#7F6000', '#5B4B8A', '#3B7EA1')


def find_cjk_font():
    for candidate in CJK_FONT_CANDIDATES:
        p = Path(candidate)
        if p.is_file():
            return p
    return None


def _nice_ticks(vmin, vmax, count=5):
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


def _fmt_num(v):
    if abs(v - round(v)) < 1e-6:
        return str(int(round(v)))
    return f'{v:.2f}'.rstrip('0').rstrip('.')


def _try_matplotlib_chart(data, out, font_path):
    """Optional 300 DPI Matplotlib publication-grade chart backend (falls back cleanly to Pillow if unavailable)."""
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
    if kind not in ('bar', 'grouped_bar', 'line', 'scatter'):
        return None
    if font_path and Path(font_path).is_file():
        fp = font_manager.FontProperties(fname=str(font_path))
    else:
        fp = None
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
            ax.bar(offs, s['values'], width=w * 0.92, label=s.get('name', f'S{idx+1}'), color=PALETTE[idx % len(PALETTE)], yerr=yerr, capsize=3 if yerr else 0)
        ax.set_xticks(x)
        ax.set_xticklabels(cats, fontproperties=fp)
    elif kind == 'line':
        for idx, s in enumerate(series):
            yerr = s.get('yerr')
            if yerr:
                ax.errorbar(x, s['values'], yerr=yerr, marker='o', capsize=3, label=s.get('name', f'S{idx+1}'), color=PALETTE[idx % len(PALETTE)])
            else:
                ax.plot(x, s['values'], marker='o', label=s.get('name', f'S{idx+1}'), color=PALETTE[idx % len(PALETTE)])
        ax.set_xticks(x)
        ax.set_xticklabels(cats, fontproperties=fp)
    elif kind == 'scatter':
        for idx, s in enumerate(series):
            xs = s.get('x', x)
            ax.scatter(xs, s['values'], label=s.get('name', f'S{idx+1}'), color=PALETTE[idx % len(PALETTE)])
    if data.get('title'):
        ax.set_title(str(data['title']), fontproperties=fp, fontsize=12)
    if data.get('xlabel'):
        ax.set_xlabel(str(data['xlabel']), fontproperties=fp)
    if data.get('ylabel'):
        ax.set_ylabel(str(data['ylabel']), fontproperties=fp)
    ax.grid(axis='y', linestyle='--', alpha=0.35)
    ax.spines['top'].set_visible(False)
    ax.spines['right'].set_visible(False)
    if len(series) > 1 or any(s.get('name') for s in series):
        ax.legend(prop=fp, frameon=False)
    fig.tight_layout()
    out_dir = Path(out)
    out_dir.mkdir(parents=True, exist_ok=True)
    ext = 'svg' if data.get('format') == 'svg' else 'png'
    target = out_dir / f'chart.{ext}'
    fig.savefig(target, dpi=300)
    plt.close(fig)
    return target


def build_chart(data, out, font_path):
    """Render a crisp, publication-ready grayscale-distinguishable academic chart (bar, grouped_bar, line, scatter)."""
    mpl_out = _try_matplotlib_chart(data, out, font_path)
    if mpl_out is not None:
        return mpl_out
    kind = data.get('chart')
    if kind not in ('bar', 'grouped_bar', 'line'):
        raise ValueError('chart 仅支持 bar、grouped_bar 或 line')
    categories = data.get('categories')
    series = data.get('series')
    if not isinstance(categories, list) or not categories or not all(isinstance(c, str) and c.strip() for c in categories):
        raise ValueError('chart 须提供非空字符串数组 categories')
    if not isinstance(series, list) or not series or len(series) > len(PALETTE):
        raise ValueError(f'series 须为 1～{len(PALETTE)} 组数据序列')
    for s in series:
        vals = s.get('values') if isinstance(s, dict) else None
        if not isinstance(vals, list) or len(vals) != len(categories) or not all(isinstance(v, (int, float)) and math.isfinite(v) for v in vals):
            raise ValueError('每组 series 须包含与 categories 等长的数值数组 values')

    W, H = 1800, 1100
    img = Image.new('RGB', (W, H), 'white')
    draw = ImageDraw.Draw(img)
    f_title = ImageFont.truetype(str(font_path), 44)
    f_axis = ImageFont.truetype(str(font_path), 32)
    f_tick = ImageFont.truetype(str(font_path), 28)
    f_val = ImageFont.truetype(str(font_path), 24)

    left, right, top, bottom = 190, W - 80, 130, H - 170
    plot_w, plot_h = right - left, bottom - top

    if data.get('title'):
        draw.text((W / 2, 52), str(data['title']), font=f_title, fill='#111111', anchor='mm')

    all_vals = [v for s in series for v in s['values']]
    if data.get('ylim') and isinstance(data['ylim'], list) and len(data['ylim']) == 2:
        y_lo, y_hi, ticks = _nice_ticks(float(data['ylim'][0]), float(data['ylim'][1]))
    else:
        raw_lo = 0.0 if kind in ('bar', 'grouped_bar') and min(all_vals) >= 0 else min(all_vals)
        raw_hi = max(all_vals) * 1.12 if max(all_vals) > 0 else max(all_vals) + 1.0
        y_lo, y_hi, ticks = _nice_ticks(raw_lo, raw_hi)

    def y_px(v):
        return bottom - (v - y_lo) / max(y_hi - y_lo, 1e-9) * plot_h

    # Gridlines & Y-axis ticks
    show_grid = data.get('grid', True)
    for tv in ticks:
        yp = y_px(tv)
        if show_grid:
            draw.line([(left, yp), (right, yp)], fill='#E0E4E8', width=2)
        draw.line([(left - 10, yp), (left, yp)], fill='#222222', width=3)
        draw.text((left - 22, yp), _fmt_num(tv), font=f_tick, fill='#222222', anchor='rm')

    # Axes
    draw.line([(left, top), (left, bottom), (right, bottom)], fill='#222222', width=4)
    if data.get('ylabel'):
        draw.text((left - 18, top - 34), str(data['ylabel']), font=f_axis, fill='#111111', anchor='lm')
    if data.get('xlabel'):
        draw.text(((left + right) / 2, H - 52), str(data['xlabel']), font=f_axis, fill='#111111', anchor='mm')

    n_cat = len(categories)
    n_ser = len(series)
    step_x = plot_w / n_cat
    show_vals = data.get('value_labels', True)

    # X ticks & categories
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
            for ci, val in enumerate(s['values']):
                cx = left + (ci + 0.5) * step_x
                x0 = cx - group_w / 2 + si * bar_w + 4
                x1 = x0 + bar_w - 8
                yv = y_px(val)
                y0, y1 = min(base_y, yv), max(base_y, yv)
                draw.rectangle([(x0, y0), (x1, y1)], fill=color, outline='#1A1A1A', width=2)
                if show_vals:
                    draw.text(((x0 + x1) / 2, y0 - 12), _fmt_num(val), font=f_val, fill='#111111', anchor='mb')
    else:
        for si, s in enumerate(series):
            color = PALETTE[si % len(PALETTE)]
            pts = [(left + (ci + 0.5) * step_x, y_px(val)) for ci, val in enumerate(s['values'])]
            if len(pts) > 1:
                draw.line(pts, fill=color, width=5)
            for ci, (px, py) in enumerate(pts):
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

    # Legend (top-right inside plot header when multiple series or named series)
    if n_ser > 1 or (series[0].get('name') and kind != 'bar'):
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

    out.mkdir(parents=True, exist_ok=False)
    img.save(out / 'chart.png', dpi=(300, 300))


def build(data, out, font=None):
    font_path = Path(font) if font else find_cjk_font()
    if not font_path or not font_path.is_file():
        raise ValueError('未自动探测到中文字体，请显式传入本地 .ttf/.ttc 字体路径')
    if 'chart' in data:
        build_chart(data, out, font_path)
        return

    layers = data.get('layers')
    if not isinstance(layers, list) or not 1 <= len(layers) <= 8 or not all(isinstance(row, list) and 1 <= len(row) <= 5 for row in layers):
        raise ValueError('请提供 1～8 层、每层 1～5 个节点的 layers 结构，复杂图请拆分')
    family = ImageFont.truetype(str(font_path), 42)
    edge_font = ImageFont.truetype(str(font_path), 28)
    width = max(map(len, layers)) * 300
    h = len(layers) * 170
    img = Image.new('RGB', (width * 3, h * 3), 'white')
    draw = ImageDraw.Draw(img)
    mx = ET.Element('mxfile')
    diagram = ET.SubElement(mx, 'diagram', name='系统设计', id='system')
    root = ET.SubElement(ET.SubElement(diagram, 'mxGraphModel', grid='1', page='0'), 'root')
    cell = lambda **kw: ET.SubElement(root, 'mxCell', **kw)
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
    margin_pad = 110 if any(pos[str(e[1]).strip()][2] > pos[str(e[0]).strip()][2] + 1 for e in data.get('edges', []) if isinstance(e, list) and len(e) in (2, 3) and str(e[0]).strip() in pos and str(e[1]).strip() in pos) else 0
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
            style=('edgeStyle=orthogonalEdgeStyle;rounded=1;endArrow=block;exitX=1;exitY=0.5;entryX=1;entryY=0.5;strokeColor=#253C53;'
                   if is_skip else 'endArrow=block;exitX=0.5;exitY=1;entryX=0.5;entryY=0;strokeColor=#253C53;'),
        )
        ET.SubElement(c, 'mxGeometry', relative='1', **{'as': 'geometry'})
        if is_skip:
            side_right = (u >= width / 2)
            lane = (width + 38 + skip_idx * 26) if side_right else (-38 - skip_idx * 26)
            skip_idx += 1
            sx = (x + (125 if side_right else -125) + x_off) * 3
            sy = y * 3
            lx = (lane + x_off) * 3
            ex = (u + (125 if side_right else -125) + x_off) * 3
            ey = v * 3
            pts = [(sx, sy), (lx, sy), (lx, ey), (ex, ey)]
            draw.line(pts, fill='#253C53', width=5, joint='curve')
            angle = math.atan2(ey - ey, ex - lx)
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
    out.mkdir(parents=True, exist_ok=False)
    ET.ElementTree(mx).write(out / 'diagram.drawio', encoding='utf-8', xml_declaration=True)
    img.save(out / 'diagram.png', dpi=(300, 300))


if __name__ == '__main__':
    ap = argparse.ArgumentParser()
    ap.add_argument('input', type=Path)
    ap.add_argument('output', type=Path)
    ap.add_argument('font', type=Path, nargs='?', default=None, help='Optional CJK .ttf/.ttc path (auto-detected if omitted)')
    a = ap.parse_args()
    build(json.loads(a.input.read_text('utf-8-sig')), a.output, a.font)

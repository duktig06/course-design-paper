"""Validate actual page labels, headings, TOC, section length and physical print spans.

v2.0.0 enhancements:
- Smart single-pass pagination (skips pass 2 when toc=False, with lightweight XML
  in-place SECTIONPAGES cache patching and pagination hint seeding for toc=True).
- Persistent LibreOffice UserProfile slot pool & content-addressed disk PDF cache.
- Thread-safe multi-core parallel PNG export pipeline with fast PNG compression.
- Reusable Windows Word/WPS COM session across passes.
"""
from __future__ import annotations

import hashlib
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import zipfile
from concurrent.futures import ThreadPoolExecutor
from io import BytesIO
from pathlib import Path
from typing import Any

import pypdfium2 as pdf
from lxml import etree as ET

from audit import check, draft_digest
from cdp.render.cache import (
    BuildCache,
    canonical_docx_hash,
    pagination_hint_key,
    renderer_signature,
)
from cdp.render.contact_sheet import generate_contact_sheets
from cdp.render.visual_qc import (
    MAX_AUTOFIT_ROUNDS,
    _norm_heading,
    detect_visual_anomalies,
    plan_auto_fit_patch,
)
from citation_tokens import plain_rich
from doctor import find_soffice
from report import Report

W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
W = '{' + W_NS + '}'


def tight(s: str) -> str:
    return re.sub(r'\s+', '', s)


def _line_has_caption(page_text: str, cap: str) -> bool:
    """Match figure/table caption anchored by line to avoid colliding with body prose citations."""
    lines = [tight(ln) for ln in page_text.splitlines() if ln.strip()]
    if any(ln == cap for ln in lines):
        return True
    for a, b in zip(lines, lines[1:]):
        if a + b == cap:
            return True
    return False


def _patch_sectionpages_cache(docx_path: Path, body_pages: int) -> bool:
    """Patch the cached text of ``SECTIONPAGES`` fields in ``word/footer*.xml`` in-place.

    Allows single-pass pagination when ``toc=False`` and ``show_total=True`` without
    re-running LibreOffice when the rendered PDF footer already matches ``body_pages``.
    """
    raw = docx_path.read_bytes()
    changed = False
    out_buf = BytesIO()
    with zipfile.ZipFile(BytesIO(raw), 'r') as zin, zipfile.ZipFile(out_buf, 'w', compression=zipfile.ZIP_DEFLATED) as zout:
        for info in zin.infolist():
            data = zin.read(info.filename)
            if re.fullmatch(r'word/footer\d*\.xml', info.filename) and b'SECTIONPAGES' in data:
                root = ET.fromstring(data, ET.XMLParser(resolve_entities=False, no_network=True))
                part_changed = False
                for para in root.iter(W + 'p'):
                    runs = [c for c in para if c.tag == W + 'r']
                    state = 0  # 0=outside, 1=saw begin, 2=saw SECTIONPAGES, 3=saw separate
                    sep_idx = -1
                    end_idx = -1
                    for idx, r in enumerate(runs):
                        fc = r.find(W + 'fldChar')
                        ftype = fc.get(W + 'fldCharType') if fc is not None else None
                        instr = r.find(W + 'instrText')
                        if ftype == 'begin':
                            state = 1
                            sep_idx = -1
                            end_idx = -1
                        elif state == 1 and instr is not None and 'SECTIONPAGES' in (instr.text or ''):
                            state = 2
                        elif state == 2 and ftype == 'separate':
                            state = 3
                            sep_idx = idx
                        elif state == 3 and ftype == 'end':
                            end_idx = idx
                            break
                    if sep_idx >= 0 and end_idx > sep_idx:
                        cache_runs = runs[sep_idx + 1:end_idx]
                        if cache_runs:
                            t_el = cache_runs[0].find(W + 't')
                            if t_el is None:
                                t_el = ET.SubElement(cache_runs[0], W + 't')
                            t_el.text = str(body_pages)
                            for extra_r in cache_runs[1:]:
                                para.remove(extra_r)
                        else:
                            new_r = ET.Element(W + 'r')
                            rpr = ET.SubElement(new_r, W + 'rPr')
                            rfonts = ET.SubElement(rpr, W + 'rFonts')
                            rfonts.set(W + 'ascii', '宋体')
                            rfonts.set(W + 'hAnsi', '宋体')
                            rfonts.set(W + 'eastAsia', '宋体')
                            sz = ET.SubElement(rpr, W + 'sz')
                            sz.set(W + 'val', '18')
                            szcs = ET.SubElement(rpr, W + 'szCs')
                            szcs.set(W + 'val', '18')
                            col = ET.SubElement(rpr, W + 'color')
                            col.set(W + 'val', '000000')
                            t_el = ET.SubElement(new_r, W + 't')
                            t_el.text = str(body_pages)
                            end_run = runs[end_idx]
                            para.insert(list(para).index(end_run), new_r)
                        part_changed = True
                if part_changed:
                    data = ET.tostring(root, encoding='UTF-8', xml_declaration=True, standalone=True)
                    changed = True
            zout.writestr(info, data)
    if changed:
        docx_path.write_bytes(out_buf.getvalue())
    return changed


def _build_fontconfig_env(work: Path, cache_dir: Path | None = None) -> dict[str, str]:
    env = os.environ.copy()
    fc_cache = cache_dir if cache_dir is not None else (work / 'cache')
    fc_cache.mkdir(parents=True, exist_ok=True)
    if sys.platform == 'darwin' and not env.get('FONTCONFIG_FILE'):
        from xml.sax.saxutils import escape
        cfg = work / 'fonts.conf'
        aliases = ''.join(
            f'<alias binding="strong"><family>{a}</family><prefer><family>{b}</family></prefer></alias>'
            for a, b in [
                ('宋体', 'Songti SC'),
                ('黑体', 'Heiti SC'),
                ('楷体', 'Kaiti SC'),
                ('楷体_GB2312', 'Kaiti SC'),
                ('仿宋', 'STFangsong'),
                ('仿宋_GB2312', 'STFangsong'),
                ('华文行楷', 'STXingkai'),
                ('华文中宋', 'STZhongsong'),
            ]
        )
        cfg.write_text(
            '<fontconfig><dir>/System/Library/Fonts</dir><dir>/Library/Fonts</dir>'
            '<dir>' + escape(str(Path.home() / 'Library/Fonts')) + '</dir>'
            '<cachedir>' + escape(str(fc_cache)) + '</cachedir>' + aliases + '</fontconfig>',
            encoding='utf-8',
        )
        env.update(FONTCONFIG_FILE=str(cfg), FONTCONFIG_PATH=str(work))
    elif sys.platform.startswith('linux') and not env.get('FONTCONFIG_FILE'):
        from xml.sax.saxutils import escape
        cfg = work / 'fonts.conf'
        aliases = ''.join(
            '<alias binding="strong"><family>' + a + '</family><prefer>'
            + ''.join(f'<family>{b}</family>' for b in prefs) + '</prefer></alias>'
            for a, prefs in [
                ('宋体', ['Noto Serif CJK SC', 'AR PL UMing CN', 'WenQuanYi Zen Hei']),
                ('黑体', ['Noto Sans CJK SC', 'WenQuanYi Zen Hei', 'WenQuanYi Micro Hei']),
                ('楷体', ['AR PL UKai CN', 'Noto Serif CJK SC', 'WenQuanYi Zen Hei']),
                ('楷体_GB2312', ['AR PL UKai CN', 'Noto Serif CJK SC', 'WenQuanYi Zen Hei']),
                ('仿宋', ['Noto Serif CJK SC', 'AR PL UMing CN', 'WenQuanYi Zen Hei']),
                ('仿宋_GB2312', ['Noto Serif CJK SC', 'AR PL UMing CN', 'WenQuanYi Zen Hei']),
                ('华文行楷', ['AR PL UKai CN', 'Noto Serif CJK SC']),
                ('华文中宋', ['Noto Serif CJK SC', 'AR PL UMing CN']),
            ]
        )
        cfg.write_text(
            '<fontconfig><include ignore_missing="yes">/etc/fonts/fonts.conf</include>'
            '<cachedir>' + escape(str(fc_cache)) + '</cachedir>' + aliases + '</fontconfig>',
            encoding='utf-8',
        )
        env.update(FONTCONFIG_FILE=str(cfg), FONTCONFIG_PATH=str(work))
    return env


def render(
    src: Path,
    work: Path,
    render_cache: dict[str, tuple[Path, str]] | None = None,
    *,
    build_cache: BuildCache | None = None,
    win_session: Any = None,
    cache_stats: dict[str, Any] | None = None,
) -> tuple[Path, str]:
    pdf_out = src.with_suffix('.pdf')
    exe, _ = find_soffice()
    rsig = renderer_signature(exe)
    doc_hash = canonical_docx_hash(src, renderer_sig=rsig)

    if render_cache is not None and doc_hash in render_cache:
        cached_pdf, cached_backend = render_cache[doc_hash]
        if Path(cached_pdf).is_file():
            shutil.copyfile(cached_pdf, pdf_out)
            if cache_stats is not None:
                cache_stats['hits'] = cache_stats.get('hits', 0) + 1
            return pdf_out, cached_backend

    if build_cache is not None:
        hit_backend = build_cache.get_pdf(doc_hash, pdf_out)
        if hit_backend is not None:
            if render_cache is not None:
                cache_copy = work / f'cache_{doc_hash[:12]}.pdf'
                shutil.copyfile(pdf_out, cache_copy)
                render_cache[doc_hash] = (cache_copy, hit_backend)
            if cache_stats is not None:
                cache_stats['disk_hits'] = cache_stats.get('disk_hits', 0) + 1
            return pdf_out, hit_backend

    if not exe:
        from cdp.render.win_com import export_pdf_com, find_win_office_com
        if find_win_office_com():
            backend = win_session.export_pdf(src, pdf_out) if win_session is not None else export_pdf_com(src, pdf_out)
            if build_cache is not None:
                build_cache.put_pdf(doc_hash, pdf_out, backend)
            if render_cache is not None:
                cache_copy = work / f'cache_{doc_hash[:12]}.pdf'
                shutil.copyfile(pdf_out, cache_copy)
                render_cache[doc_hash] = (cache_copy, backend)
            return pdf_out, backend
        raise SystemExit('Install LibreOffice (or Word/WPS on Windows) or set SOFFICE to its executable')

    fc_dir = build_cache.fontconfig_cache_dir if build_cache is not None else None
    env = _build_fontconfig_env(work, cache_dir=fc_dir)

    if build_cache is not None:
        profile_ctx = build_cache.acquire_lo_profile(work)
    else:
        from contextlib import nullcontext
        profile_ctx = nullcontext(work / 'profile')

    with profile_ctx as profile_dir:
        subprocess.run(
            [
                exe,
                '--headless',
                '--norestore',
                '--nolockcheck',
                '-env:UserInstallation=' + profile_dir.as_uri(),
                '--convert-to',
                'pdf',
                '--outdir',
                str(work),
                str(src),
            ],
            check=True,
            timeout=120,
            env=env,
            stdout=subprocess.DEVNULL,
            stderr=subprocess.PIPE,
        )

    if pdf_out.is_file():
        if build_cache is not None:
            build_cache.put_pdf(doc_hash, pdf_out, 'LibreOffice')
        if render_cache is not None:
            cache_copy = work / f'cache_{doc_hash[:12]}.pdf'
            shutil.copyfile(pdf_out, cache_copy)
            render_cache[doc_hash] = (cache_copy, 'LibreOffice')
    return pdf_out, 'LibreOffice'


def _export_page_images(doc, folder: Path, page_indices: list[int] | None = None, scale: float = 1.75) -> list[str]:
    """Export PDF pages to PNG using a thread-safe producer-consumer pipeline.

    PDFium bitmap rendering runs safely on the calling thread while PIL PNG compression
    fans out across worker threads with ``compress_level=1``.
    """
    indices = list(range(len(doc))) if page_indices is None else list(page_indices)
    if not indices:
        return []
    written: list[str] = []

    def _save_png(img, dest: Path) -> str:
        try:
            img.save(dest, 'PNG', compress_level=1)
        finally:
            img.close()
        return dest.name

    workers = min(4, max(1, os.cpu_count() or 2), len(indices))
    if workers <= 1:
        for j in indices:
            p = doc[j]
            try:
                img = p.render(scale=scale).to_pil()
            finally:
                p.close()
            written.append(_save_png(img, folder / f'page-{j+1:03}.png'))
        return written

    futures = []
    with ThreadPoolExecutor(max_workers=workers) as pool:
        for j in indices:
            p = doc[j]
            try:
                img = p.render(scale=scale).to_pil()
            finally:
                p.close()
            dest = folder / f'page-{j+1:03}.png'
            futures.append(pool.submit(_save_png, img, dest))
        for fut in futures:
            written.append(fut.result())
    return written


def measure(doc, report):
    pages = []
    footers = {}
    roman = {}
    issues = []
    roman_re = re.compile(r'^[IVXLCDMivxlcdm]+$')
    for i, p in enumerate(doc):
        t = p.get_textpage()
        try:
            y = min(54, report.margins[1] * 72 / 2.54 - 1)
            value = t.get_text_bounded(0, 0, p.get_width(), y).strip()
            if value:
                digits = [int(v) for v in re.findall(r'\d+', value)]
                if digits:
                    footers[i] = digits
                elif roman_re.fullmatch(re.sub(r'\s+', '', value)):
                    roman[i] = re.sub(r'\s+', '', value)
                else:
                    raise ValueError(f'物理页 {i+1} 页脚无法识别：{value}')
            pages.append(t.get_text_bounded(0, y, p.get_width(), p.get_height()))
            if not pages[-1].strip():
                issues.append(f'检查空白或纯图片页 {i+1}')
            if abs(p.get_width() - 595) > 2 or abs(p.get_height() - 842) > 2:
                issues.append(f'纸张异常 {i+1}')
        finally:
            t.close()
            p.close()
    if not footers:
        raise ValueError('找不到正文页脚，请核对分节和字体')
    start = min(footers)
    end = max(footers) + 1
    expect_front = (
        report.has_cover
        or bool(report.front_pages)
        or report.toc
        or (report.abstract_layout == 'separate' and bool(report.d.get('abstract')))
    )
    if (start == 0 and expect_front) or list(footers) != list(range(start, end)) or any(v[0] != i - start + 1 for i, v in footers.items()):
        raise ValueError('前置页带页码、正文页脚缺失或不连续')
    if any(i >= start for i in roman):
        raise ValueError('正文区出现罗马数字页码')
    expect_roman = (
        (report.abstract_layout == 'separate' and report.abstract_page_num in ('roman', 'lower_roman') and bool(report.d.get('abstract')))
        or (report.toc and report.toc_page_num in ('roman_restart', 'roman_continue', 'lower_roman_restart', 'lower_roman_continue'))
    )
    if roman and not expect_roman:
        raise ValueError('前置页出现未配置的罗马数字页码')
    if end != len(doc):
        raise ValueError('正文尾页未连续编号')

    marks = [(m.get_title(), m.get_dest().get_index()) for m in doc.get_toc() if m.get_dest()]
    if [_norm_heading(x[0]) for x in marks] != [_norm_heading(x[1]) for x in report.entries]:
        raise ValueError('PDF书签顺序与正文标题不一致，请核查标题样式及字体')
    mapping = {str(n): pos - start + 1 for (n, _s, _lvl), (_, pos) in zip(report.entries, marks)}
    if any(not 1 <= v <= end - start for v in mapping.values()):
        raise ValueError('正文标题落在编号范围外')
    front = int(report.has_cover) + len(report.front_pages)
    toc_pages = []
    if report.toc:
        indexes = [i for i in range(start) if tight(pages[i]).startswith('目录')]
        if len(indexes) != 1:
            raise ValueError('目录须单独起页且只出现一次')
        toc_pages = list(range(indexes[0], start))
    if report.abstract_layout != 'separate':
        if (toc_pages[0] if toc_pages else start) != front:
            issues.append('检查封面、说明或评审表跨页')
    return (
        dict(
            physical_pages=len(doc),
            roman={str(k + 1): v for k, v in roman.items()},
            toc_physical=[i + 1 for i in toc_pages],
            body_first=start + 1,
            body_last=end,
            body_pages=end - start,
            main_pages=None,
            pages=mapping,
            review=issues,
        ),
        pages,
        footers,
    )


def check_rules(doc, report, stats, by_page):
    stats['table_errors'] = []
    stats['table_pages'] = {}
    width = report.width * 72 / 2.54
    for pos, captions in by_page.items():
        page = doc[pos]
        try:
            body_top = page.get_height() - report.margins[0] * 72 / 2.54
            strokes = []
            available = True
            for obj in page.get_objects(filter=[pdf.raw.FPDF_PAGEOBJ_PATH]):
                bounds = getattr(obj, 'get_bounds', None) or getattr(obj, 'get_pos', None)
                if not bounds:
                    stats['review'].append(f'物理页{pos+1}需放大检查三线表')
                    available = False
                    break
                x, y, r, t = bounds()
                if report.header_spec and report.header_spec.get('border_bottom', True) and y > body_top and t - y <= 5:
                    continue
                if (abs(r - x - width) < 8 and t - y <= 5) or (r - x <= 5 and t - y > 6):
                    strokes.append((round((y + t) / 2, 2), abs(r - x) > 8, pdf.raw.FPDFPageObj_GetDashCount(obj)))
        finally:
            page.close()
        if not available:
            continue
        horizontal = sum(h for _, h, _ in strokes)
        dashed = sum(d > 0 for _, _, d in strokes)
        vertical = len(strokes) - horizontal
        stats['table_pages'][str(pos + 1)] = dict(
            tables=len(captions), horizontal=horizontal, vertical=vertical, dashed=dashed,
        )
        long_set = {tight(c) for c in getattr(report, 'long_table_captions', set())}
        has_long = any(c in long_set for c in captions)
        min_h = 2 * len(captions) if has_long else 3 * len(captions)
        max_h = 3 * len(captions)
        if dashed or vertical or not (min_h <= horizontal <= max_h):
            stats['table_errors'].append(
                f'物理页{pos+1}三线表预览异常，{len(captions)}表、'
                f'{horizontal}横线、{vertical}竖线、{dashed}虚线。检查跨页、线型或渲染器，并逐表放大复核'
            )


def inspect_page_layout(doc, report, stats, pages, footers):
    """Detect stranded bottom headings, large bottom whitespace, stretched justified lines,
    table header wraps, and margin overflows."""
    return detect_visual_anomalies(doc, report, stats, pages, footers)


def verify_render(doc, report, stats, pages, footers):
    issues = stats['review']
    for i, values in footers.items():
        expected = [i - stats['body_first'] + 2]
        if report.total:
            expected.append(stats['body_pages'])
        if values != expected:
            raise ValueError(f'物理页{i+1}页脚{values}不匹配{expected}')
    if report.toc:
        actual = []
        for phys in stats['toc_physical']:
            p = doc[phys - 1]
            try:
                right = p.get_width() - report.margins[3] * 72 / 2.54
                tp = p.get_textpage()
                try:
                    tx = tp.get_text_bounded(right - 32, 54, right + 4, p.get_height() - 40)
                finally:
                    tp.close()
            finally:
                p.close()
            actual.extend(int(v) for v in re.findall(r'(\d+)\s*$', tx, re.M))
        expected = [stats['pages'][str(n)] for n, _s, lvl in report.entries if lvl <= report.depth]
        if actual != expected:
            raise ValueError('打印目录与实际正文页码不一致，请检查制表位、超长标题、字体及域缓存：' + str((actual, expected)))
    by_page = {}
    app_num = report.appendix_numbering
    groups = (
        [(report.d['blocks'] + report.d.get('appendix', []), False)]
        if app_num == 'continuous'
        else [(report.d['blocks'], False), (report.d.get('appendix', []), True)]
    )
    for group_items, is_app in groups:
        for key, base_label in [('figure', '图'), ('table', '表')]:
            prefix = (
                (('图A-' if key == 'figure' else '表A-') if app_num == 'alpha' else ('附图' if key == 'figure' else '附表'))
                if is_app
                else base_label
            )
            for j, e in enumerate([b for b in group_items if isinstance(b, dict) and key in b], 1):
                cap = tight(plain_rich(prefix + str(j) + e[key], short=False, appendix_numbering=app_num))
                found = [k for k in footers if _line_has_caption(pages[k], cap)]
                if not found:
                    found = [k for k in footers if cap in tight(pages[k])]
                if len(found) != 1:
                    raise ValueError('未找到唯一图表题注，请核对版面或文字提取 ' + cap)
                elif key == 'figure':
                    page = doc[found[0]]
                    try:
                        if not any(obj.type == pdf.raw.FPDF_PAGEOBJ_IMAGE for obj in page.get_objects()):
                            raise ValueError('图片可能与题注分离 ' + cap)
                    finally:
                        page.close()
                else:
                    pos = found[0]
                    by_page.setdefault(pos, []).append(cap)
                    page_tight = tight(pages[pos])
                    is_long = cap in {tight(c) for c in getattr(report, 'long_table_captions', set())}
                    if not is_long and any(
                        tight(plain_rich(str(v), short=False, appendix_numbering=app_num)) not in page_tight
                        for row in e['rows']
                        for v in row
                        if '{math:' not in str(v)
                    ):
                        issues.append('表格跨页或内容未完整提取 ' + cap)
    if report.table_style == 'three':
        check_rules(doc, report, stats, by_page)
    elif by_page:
        issues.append('按教师表格样式放大复核实际边框和跨页 ' + report.table_style)
    inspect_page_layout(doc, report, stats, pages, footers)


def _footers_match_total(footers: dict[int, list[int]], stats: dict[str, Any]) -> bool:
    for i, values in footers.items():
        if values != [i - stats['body_first'] + 2, stats['body_pages']]:
            return False
    return True


def paginate(
    writer,
    folder: Path,
    images: bool = True,
    *,
    use_cache: bool = True,
    fast: bool = False,
    seed_cache: dict[str, Any] | None = None,
    hint_key: str | None = None,
    sanitize: bool = True,
    auto_fit: bool = False,
    draft_ref: dict[str, Any] | None = None,
    draft_base_dir: Path | None = None,
    emit_json: bool = True,
):
    folder = folder.resolve()
    folder.mkdir(parents=True, exist_ok=False)
    build_cache = BuildCache(enabled=use_cache)
    cache = dict(seed_cache) if seed_cache else {}
    render_cache: dict[str, tuple[Path, str]] = {}
    cache_stats: dict[str, int] = {'hits': 0, 'disk_hits': 0}
    working_draft = dict(draft_ref) if draft_ref is not None else None
    original_widths: dict[str, float] = {}
    auto_fit_actions: list[dict[str, Any]] = []
    total_passes = 0

    exe, _ = find_soffice()
    win_ctx = None
    if not exe and os.name == 'nt':
        from cdp.render.win_com import WinOfficeSession, find_win_office_com
        if find_win_office_com():
            win_ctx = WinOfficeSession()

    try:
        win_session = win_ctx.__enter__() if win_ctx is not None else None
        with tempfile.TemporaryDirectory() as tmp:
            work = Path(tmp)
            max_af_rounds = MAX_AUTOFIT_ROUNDS if (auto_fit and working_draft is not None and draft_base_dir is not None) else 0
            for af_round in range(max_af_rounds + 1):
                converged_result = None
                for pass_id in range(5):
                    total_passes += 1
                    f = work / f'af{af_round}_pass{pass_id}.docx'
                    if working_draft is not None and draft_base_dir is not None and af_round > 0:
                        report = Report({**working_draft, **cache}, draft_base_dir)
                        report.build().save(f)
                    else:
                        report = writer(f, cache)
                    pdfpath, renderer_name = render(
                        f,
                        work,
                        render_cache=render_cache,
                        build_cache=build_cache,
                        win_session=win_session,
                        cache_stats=cache_stats,
                    )
                    with pdf.PdfDocument(pdfpath) as doc:
                        stats, pages, footers = measure(doc, report)
                        fresh = {k: stats[k] for k in ('pages', 'body_pages')}

                        converged = False
                        if not report.toc and not report.total:
                            converged = True
                        elif not report.toc and report.total:
                            if _footers_match_total(footers, stats):
                                if str(report.d.get('body_pages', '')) != str(stats['body_pages']):
                                    _patch_sectionpages_cache(f, stats['body_pages'])
                                converged = True
                        elif fresh == cache:
                            converged = True

                        if not converged:
                            cache = fresh
                            continue

                        verify_render(doc, report, stats, pages, footers)
                        anomalies = stats.get('visual_anomalies', [])

                        # Check whether bounded Auto-Fit can repair large_bottom_whitespace
                        if af_round < max_af_rounds and working_draft is not None:
                            patched_draft, round_actions = plan_auto_fit_patch(
                                working_draft, anomalies, original_widths, report.width, af_round + 1,
                            )
                            if round_actions:
                                working_draft = patched_draft
                                auto_fit_actions.extend(round_actions)
                                cache = fresh  # seed next round with current pagination
                                converged_result = 'retry'
                                break

                        if hint_key is not None and report.toc:
                            build_cache.put_pagination_hint(hint_key, stats['pages'], stats['body_pages'])

                        # Export Contact Sheets + single-page PNGs
                        contact_sheets: list[str] = []
                        exported_pages: list[str] = []
                        anomaly_pages = sorted({int(a['page']) for a in anomalies if a.get('page')})
                        if images:
                            contact_sheets = generate_contact_sheets(doc, folder, stats, report, anomalies)
                            if fast:
                                # Fast mode: export full-res single PNGs only for anomalous pages
                                exported_pages = _export_page_images(doc, folder, [p - 1 for p in anomaly_pages])
                            else:
                                exported_pages = _export_page_images(doc, folder)

                        stats['renderer'] = renderer_name
                        stats['render_passes'] = total_passes
                        stats['cache_hits'] = cache_stats['hits'] + cache_stats['disk_hits']
                        stats['auto_fit_actions'] = auto_fit_actions
                        stats['contact_sheets'] = contact_sheets
                        stats['anomalies_summary'] = {
                            'total': len(anomalies),
                            'pages': anomaly_pages,
                            'by_kind': {
                                k: sum(1 for a in anomalies if a.get('kind') == k)
                                for k in sorted({a['kind'] for a in anomalies})
                            },
                            'contact_sheets': contact_sheets,
                            'anomaly_page_images': [f'page-{p:03}.png' for p in anomaly_pages if f'page-{p:03}.png' in exported_pages],
                        }
                        stats['entries'] = [
                            dict(title=s, level=lvl, page=stats['pages'][str(n)])
                            for n, s, lvl in report.entries
                            if report.toc and lvl <= report.depth
                        ]
                        if sanitize:
                            from sanitize import sanitize_docx_inplace
                            sanitize_docx_inplace(f)
                        stats['document_sha256'] = hashlib.sha256(f.read_bytes()).hexdigest()
                        raw_draft = draft_ref if draft_ref is not None else getattr(report, 'raw_d', report.d)
                        stats['draft_sha256'] = draft_digest(raw_draft)
                        audit = check(f, raw_draft, stats, base_dir=report.base)
                        if getattr(report, 'code_warnings', None):
                            audit['review'] = sorted(set(audit['review'] + list(report.code_warnings)))
                        stats['source_hashes'] = {k: v['sha256'] for k, v in audit['evidence']['verified_local'].items()}
                        stats['binding_hashes'] = {k: v['sha256'] for k, v in audit['evidence'].get('verified_bindings', {}).items()}
                        stats['layout_adjustments'] = getattr(report, 'layout_adjustments', [])
                        (folder / 'audit.json').write_text(json.dumps(audit, ensure_ascii=False, indent=2), 'utf-8')
                        stats['body_units'] = audit['body']['units']
                        stats['errors'] = audit['errors']
                        stats['review'] = audit['review']
                        stats['document'] = 'draft.docx' if stats['errors'] else 'report.docx'
                        (folder / 'layout.json').write_text(json.dumps(stats, ensure_ascii=False, indent=2), 'utf-8')
                        if emit_json:
                            print(json.dumps({k: v for k, v in stats.items() if k not in ('entries', 'pages')}, ensure_ascii=False))
                        shutil.copyfile(f, folder / stats['document'])
                        shutil.copyfile(pdfpath, folder / 'check.pdf')
                        return stats

                if converged_result != 'retry':
                    break
    finally:
        if win_ctx is not None:
            win_ctx.close()
    raise ValueError('多次回填后分页仍不稳定，请在 Word 中核对')


def preview(
    draft: Path,
    folder: Path,
    images: bool = True,
    *,
    use_cache: bool = True,
    fast: bool = False,
    sanitize: bool = True,
    auto_fit: bool = True,
    emit_json: bool = True,
):
    src = json.loads(draft.read_text('utf-8-sig'))
    for k in ('pages', 'body_pages'):
        src.pop(k, None)
    base_dir = draft.resolve().parent
    hkey = pagination_hint_key(src, base_dir)
    seed = BuildCache(enabled=use_cache).get_pagination_hint(hkey) if use_cache else None

    def writer(f, cache):
        report = Report({**src, **cache}, base_dir)
        report.build().save(f)
        return report

    return paginate(
        writer,
        folder,
        images,
        use_cache=use_cache,
        fast=fast,
        seed_cache=seed,
        hint_key=hkey,
        sanitize=sanitize,
        auto_fit=auto_fit,
        draft_ref=src,
        draft_base_dir=base_dir,
        emit_json=emit_json,
    )


__all__ = [
    '_export_page_images',
    '_line_has_caption',
    '_norm_heading',
    '_patch_sectionpages_cache',
    'check_rules',
    'inspect_page_layout',
    'measure',
    'paginate',
    'preview',
    'render',
    'tight',
    'verify_render',
]

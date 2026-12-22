"""Bidirectional citation reconciliation (numeric & author-year), GB/T 7714-2015/2025 checks,
and BibTeX/RIS/CSL-JSON/EndNote(.enw)/CNKI-RefWorks reference importer. Offline and read-only."""
from __future__ import annotations

import argparse
import json
import re
import zipfile
from pathlib import Path
from typing import Any

from citation_tokens import NUMERIC, numbers, iter_text

AUDIT_STANDARDS = ('gbt2015', 'gbt2025', 'apa7', 'ieee')
DOC_TYPES = {
    'M', 'C', 'N', 'J', 'D', 'R', 'S', 'P', 'DB', 'CP', 'EB', 'A', 'G', 'Z', 'CM', 'DS', 'MP',
    'M/OL', 'C/OL', 'N/OL', 'J/OL', 'D/OL', 'R/OL', 'S/OL', 'P/OL', 'DB/OL', 'CP/OL', 'EB/OL',
    'M/CD', 'DB/CD', 'CP/DK', 'EB/MT',
}
REF_HEAD_RE = re.compile(r'^(?:第?[0-9一二三四五六七八九十]+[章.、．\s　]*)?(?:参考文献|references?)\s*$', re.I)
STOP_HEAD_RE = re.compile(
    r'^(?:第?[0-9一二三四五六七八九十]+[章.、．\s　]*)?'
    r'(?:附录.*|致\s*谢.*|acknowledg(?:e)?ments?.*|appendix.*|.*(?:评审表|验收表|评定表|成绩评定|声明|授权书))\s*$',
    re.I,
)
MAX_ARCHIVE_BYTES = 250_000_000


def _norm_key(s: str) -> str:
    """Normalize text for case- and punctuation-insensitive duplicate detection."""
    return re.sub(r'[\W_]+', '', s.casefold())


def _is_cjk(s: str) -> bool:
    """Return ``True`` if ``s`` contains at least one CJK Unified Ideograph."""
    return bool(re.search(r'[\u4e00-\u9fff]', s))


def _is_toc_style(style_name: str) -> bool:
    """Return ``True`` if a Word style name corresponds to a TOC paragraph style."""
    compact = re.sub(r'\s+', '', style_name or '').lower()
    return compact.startswith('toc') or compact.startswith('目录')


def _load_lines(path: Path, draft: dict[str, Any] | None = None) -> tuple[list[str], list[str]]:
    """Extract ``(body_lines, raw_reference_lines)`` from ``.docx``, ``.md``/``.txt``, or ``.json``."""
    ext = path.suffix.lower()
    if ext == '.json':
        d = draft if draft is not None else json.loads(path.read_text('utf-8-sig'))
        body = [line for block in d.get('blocks', []) for line in iter_text(block)]
        body.extend(str(fn) for fn in d.get('footnotes', []) if str(fn).strip())
        refs = d.get('references', [])
        if d.get('citation_style') != 'author-year':
            refs = [f'[{i}] {r}' for i, r in enumerate(refs, 1)]
        return body, refs

    if ext == '.docx':
        with zipfile.ZipFile(path) as z:
            if sum(i.file_size for i in z.infolist()) > MAX_ARCHIVE_BYTES:
                raise ValueError('文件过大，请分段核对')
            footnote_lines = []
            if 'word/footnotes.xml' in z.namelist():
                from lxml import etree as ET
                W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
                froot = ET.fromstring(z.read('word/footnotes.xml'), ET.XMLParser(resolve_entities=False, no_network=True))
                for fn in froot.iter(W + 'footnote'):
                    if fn.get(W + 'type') in ('separator', 'continuationSeparator'):
                        continue
                    txt = ''.join(t.text or '' for t in fn.iter(W + 't')).strip()
                    if txt:
                        footnote_lines.append(txt)

        from docx import Document
        from docx.oxml.ns import qn
        from docx.table import Table
        from docx.text.paragraph import Paragraph

        doc = Document(path)
        has_report_body = 'ReportBody' in doc.styles
        body, refs = [], []
        section = 'pre' if has_report_body else 'body'
        in_toc_field = False

        for child in doc._element.body:
            if child.tag == qn('w:p'):
                p = Paragraph(child, doc)
                sname = p.style.name if p.style else ''
                instrs = ' '.join(child.xpath('.//w:instrText/text()'))
                if re.search(r'\bTOC\b', instrs):
                    in_toc_field = True
                has_sect_break = bool(child.xpath('./w:pPr/w:sectPr'))
                txt = p.text.strip()
                if in_toc_field:
                    if any(fc.get(qn('w:fldCharType')) == 'end' for fc in child.xpath('.//w:fldChar')) and not _is_toc_style(sname):
                        in_toc_field = False
                    if _is_toc_style(sname) or '\t' in p.text or re.search(r'\bPAGEREF\b|\bTOC\b', instrs):
                        if has_sect_break:
                            in_toc_field = False
                        continue
                if _is_toc_style(sname) or sname=='ReportCode':
                    continue
                if not txt:
                    if section == 'refs' and has_sect_break:
                        section = 'after'
                    continue

                is_head = sname.startswith('Heading') or bool(child.xpath('./w:pPr/w:outlineLvl'))
                if REF_HEAD_RE.match(txt):
                    section = 'refs'
                    continue
                if section == 'pre':
                    if sname == 'Heading 1' and re.sub(r'\s+', '', txt) not in ('摘要', 'Abstract'):
                        section = 'body'
                    else:
                        continue
                elif section == 'refs':
                    if STOP_HEAD_RE.match(txt) or sname.startswith('Heading'):
                        section = 'after'
                        continue
                    refs.append(txt)
                    if has_sect_break:
                        section = 'after'
                    continue
                elif section == 'body':
                    if STOP_HEAD_RE.match(txt) and is_head:
                        section = 'after'
                        continue
                    body.append(txt)
            elif child.tag == qn('w:tbl') and section == 'body':
                tbl = Table(child, doc)
                for row in tbl.rows:
                    seen_tc = set()
                    for cell in row.cells:
                        if id(cell._tc) in seen_tc:
                            continue
                        seen_tc.add(id(cell._tc))
                        ctext = cell.text.strip()
                        if ctext:
                            body.append(ctext)
        body.extend(footnote_lines)
        return body, refs

    raw = path.read_text('utf-8-sig').splitlines()
    paras = []
    in_code = False
    for line in raw:
        s = line.strip()
        if s.startswith('```'):
            in_code = not in_code
            continue
        if in_code or not s:
            continue
        style = 'Heading 1' if s.startswith('#') else 'Normal'
        paras.append((style, re.sub(r'^#+\s*', '', s)))

    body, refs = [], []
    section = 'body'
    for style, text in paras:
        if REF_HEAD_RE.match(text):
            section = 'refs'
            continue
        if section == 'refs' and (STOP_HEAD_RE.match(text) or style.startswith('Heading')):
            section = 'after'
            continue
        if section == 'body':
            body.append(text)
        elif section == 'refs':
            refs.append(text)
    return body, refs


def _extract_numeric_citations(lines: list[str]) -> list[int]:
    """Return numeric citation IDs in order of first appearance across ``lines``."""
    order = []
    seen = set()
    for line in lines:
        cleaned = re.sub(r'\[[^\]]+\]\([^)]+\)|https?://\S+', '', line)
        for m in NUMERIC.finditer(cleaned):
            for n in numbers(m.group()):
                if n not in seen:
                    seen.add(n)
                    order.append(n)
    return order


def _author_key(raw: str) -> str:
    """Extract normalized first-author surname/key for author-year citation matching."""
    raw = raw.strip().strip('[]()（）')
    raw = re.sub(r'\s*(?:等|et\s+al\.?)$', '', raw, flags=re.I).strip()
    if _is_cjk(raw):
        first = re.split(r'[、，,&\s]+|(?<=[\u4e00-\u9fff]{2})[和与](?=[\u4e00-\u9fff]{2})', raw)[0]
        return first
    first = re.split(r'[,&]|\band\b', raw, flags=re.I)[0].strip()
    parts = first.split()
    if not parts:
        return ''
    # GB/T renders 'VAN DER BERG K' while the inline citation uses 'van der Berg'.
    while len(parts) > 1 and re.fullmatch(r'[A-Z]{1,2}\.?', parts[-1]):
        parts.pop()
    return parts[-1].casefold()


def _extract_author_year_citations(lines: list[str]) -> list[dict[str, str]]:
    """Extract unique parenthetical and narrative author-year citations from ``lines``."""
    cites = []
    seen = set()
    paren_re = re.compile(r'[（(]([^()（）]{2,160})[）)]')
    surname = r"(?:(?:van|von|de|der|den|del|della|la|le|da|di)\s+)*[A-Z][A-Za-z\-\']+"
    en_auth = rf'{surname}(?:\s+(?:&|and)\s+{surname}|\s+et\s+al\.?)?'
    zh_auth = r'[\u4e00-\u9fff]{2,4}(?:等|[、和与][\u4e00-\u9fff]{2,4})?'
    item_re = re.compile(
        rf'({en_auth}|{zh_auth})\s*[,，]\s*((?:19|20)\d{{2}}[a-z]?(?:\s*[,，]\s*(?:19|20)\d{{2}}[a-z]?)*)'
        r'(?:\s*[,，:：]\s*(?:pp?\.?\s*)?\d+(?:\s*[-–—]\s*\d+)?)?'
    )
    narr_re = re.compile(
        rf'(?<![A-Za-z])({en_auth}|{zh_auth})\s*[（(]\s*((?:19|20)\d{{2}}[a-z]?)'
        r'(?:\s*[,，:：]\s*(?:pp?\.?\s*)?\d+(?:\s*[-–—]\s*\d+)?)?\s*[）)]'
    )
    for line in lines:
        for pm in paren_re.finditer(line):
            for seg in re.split(r'[;；]', pm.group(1)):
                for m in item_re.finditer(seg):
                    auth = _author_key(m.group(1))
                    for yr in re.findall(r'(?:19|20)\d{2}[a-z]?', m.group(2)):
                        key = (auth, yr.lower())
                        if key not in seen:
                            seen.add(key)
                            cites.append(dict(raw=m.group(0).strip(), author=key[0], year=key[1]))
        for m in narr_re.finditer(line):
            key = (_author_key(m.group(1)), m.group(2).lower())
            if key not in seen:
                seen.add(key)
                cites.append(dict(raw=m.group(0).strip(), author=key[0], year=key[1]))
    return cites


def _parse_ref_entry(raw: str, idx: int) -> dict[str, Any]:
    """Parse one raw reference line into index, text, first-author key, and publication year."""
    m = re.match(r'^\[(\d+)\]\s*(.+)$', raw.strip())
    if m:
        num, text = int(m.group(1)), m.group(2).strip()
    else:
        num, text = idx, raw.strip()
    first_seg = re.split(r'[.。]', text, maxsplit=1)[0]
    first_author = re.split(r'[,，、]', first_seg)[0].strip()
    publication = re.split(r'\[[A-Za-z]+(?:/[A-Za-z]+)?\]', text, maxsplit=1)[-1]
    publication = re.split(r'https?://|(?:doi:\s*)?10\.\d{4,9}/', publication, flags=re.I)[0]
    year_m = re.search(r'(?<!\d)((?:19|20)\d{2}[a-z]?)(?!\d)', publication)
    if not year_m:
        year_m = re.search(r'[,，.。]\s*((?:19|20)\d{2}[a-z]?)\s*[.。]',text)
    return dict(
        index=num,
        raw=raw.strip(),
        text=text,
        author_key=_author_key(first_author) if first_author else '',
        year=year_m.group(1).lower() if year_m else '',
    )


def check_gbt7714(ref_text: str, standard: str = 'gbt2015') -> tuple[list[str], list[str]]:
    """Check one reference string (without leading [n]) against GB/T 7714-2015 or 2025."""
    issues = []
    warnings = []
    if re.search(r'［[A-Za-z/]+］', ref_text):
        issues.append('文献类型标识使用了全角方括号，应改为半角 [J]/[M] 等')
    m_type = re.search(r'\[([A-Za-z]+(?:/[A-Za-z]+)?)\]', ref_text)
    dtype = m_type.group(1).upper() if m_type else None
    if not dtype:
        issues.append('缺少文献类型标识（如 [J]、[M]、[D]、[C]、[EB/OL]）')
    elif dtype not in DOC_TYPES:
        warnings.append(f'非标准文献类型标识 [{dtype}]，请核对 GB/T 7714')
    if not re.search(r'(?:18|19|20)\d{2}', ref_text):
        issues.append('缺少4位出版年份')
    if re.search(r'\bet\.\s*al\b|\bet\s+al\.\.|等\.\.', ref_text, re.I):
        issues.append('多作者省略写法不规范，英文应为 ", et al."（et 后不加点），中文应为 ", 等."')
    if re.search(r'，\s*et\s+al\b', ref_text, re.I):
        warnings.append('英文 et al. 前建议使用半角逗号 ", et al."')
    pub_tail = ref_text[m_type.end():] if m_type else ref_text
    if re.search(r'\d+\s*[~～—–]\s*\d+', pub_tail):
        issues.append('页码或起止范围应使用半角短横线 "-"，勿用 "~" 或 "—"')
    if dtype in ('J', 'J/OL'):
        if not re.search(r'(?:18|19|20)\d{2}\s*[,，]\s*\d+', ref_text) and not re.search(r':\s*\d+', ref_text):
            warnings.append('期刊文献 [J] 建议核对 "年, 卷(期): 起止页码"')
    if dtype and dtype.endswith('/OL'):
        if not re.search(r'https?://\S+|doi:', ref_text, re.I):
            issues.append(f'电子文献 [{dtype}] 缺少可访问路径 URL 或 DOI')
        if not re.search(r'\[\d{4}-\d{2}-\d{2}\]', ref_text):
            warnings.append(f'电子文献 [{dtype}] 建议注明引用/更新日期 [YYYY-MM-DD]')
    if standard == 'gbt2025' and dtype in ('J', 'J/OL', 'C', 'EB/OL') and not re.search(r'doi:|https?://doi\.org/', ref_text, re.I):
        warnings.append('GB/T 7714-2025 建议为有永久标识符的文献补注 DOI/PID')
    if not ref_text.endswith('.') and not re.search(r'https?://\S+$', ref_text):
        warnings.append('著录末尾通常以半角句点 "." 结尾（URL 结尾除外）')
    return issues, warnings


def audit_file(path: Path, style: str = 'auto', standard: str | None = None) -> dict[str, Any]:
    """Run offline bidirectional citation reconciliation and GB/T 7714 checks on ``path``."""
    draft = json.loads(path.read_text('utf-8-sig')) if path.suffix.lower() == '.json' else None
    if draft and standard is None:
        standard = draft.get('citation_format')
    if standard is None or standard == 'gbt-ay':
        standard = 'gbt2015'
    body_lines, raw_refs = _load_lines(path, draft)
    entries = [_parse_ref_entry(r, i) for i, r in enumerate(raw_refs, 1)]
    numeric_error = None
    try:
        num_cites = _extract_numeric_citations(body_lines)
    except ValueError as exc:
        numeric_error = str(exc)
        num_cites = []
    ay_cites = _extract_author_year_citations(body_lines)

    if style == 'auto':
        has_numbered_refs = bool(raw_refs and re.match(r'^\[\d+\]', raw_refs[0]))
        if num_cites or has_numbered_refs:
            style = 'numeric'
        elif ay_cites:
            style = 'author-year'
        else:
            style = 'numeric'

    errors = [numeric_error] if numeric_error else []
    warnings = []
    orphan_citations = []
    uncited_references = []
    order_violations = []
    duplicates = []
    format_issues = []

    check_gbt = standard in ('gbt2015', 'gbt2025')
    if standard not in AUDIT_STANDARDS:
        errors.append(f'暂不支持自动核对 {standard}，请人工复核引文与文献表')
    elif not check_gbt:
        warnings.append(f'{standard} 仅核对引文与题录的对应关系，请人工复核著录格式')
    seen_norm = {}
    for e in entries:
        nk = _norm_key(e['text'])
        if nk in seen_norm:
            duplicates.append(dict(first=seen_norm[nk], duplicate=e['index'], text=e['text'][:80]))
            errors.append(f'参考文献第 {e["index"]} 条与第 {seen_norm[nk]} 条重复')
        else:
            seen_norm[nk] = e['index']
        if not check_gbt:
            continue
        fi, fw = check_gbt7714(e['text'], standard)
        if fi or fw:
            format_issues.append(dict(index=e['index'], errors=fi, warnings=fw, preview=e['text'][:80]))
        for msg in fi:
            errors.append(f'文献[{e["index"]}] {msg}')
        for msg in fw:
            warnings.append(f'文献[{e["index"]}] {msg}')

    if style == 'numeric':
        ref_nums = [e['index'] for e in entries]
        ref_set = set(ref_nums)
        cite_set = set(num_cites)
        for n in num_cites:
            if n not in ref_set:
                orphan_citations.append(n)
                errors.append(f'正文引用 [{n}] 在参考文献表中缺失')
        for n in ref_nums:
            if n not in cite_set:
                uncited_references.append(n)
                errors.append(f'参考文献 [{n}] 未在正文中引用')
        if ref_nums and ref_nums != list(range(1, len(ref_nums) + 1)):
            errors.append(f'参考文献序号不连续：{ref_nums[:10]}')
        expected_order = sorted(cite_set)
        if num_cites != expected_order:
            order_violations = num_cites
            errors.append(f'顺序编码首次出现顺序有误：实际 {num_cites[:15]}，应按 1..N 递增')
    else:
        ref_keys = {(e['author_key'], e['year']): e['index'] for e in entries if e['author_key'] and e['year']}
        matched_refs = set()
        for c in ay_cites:
            k = (c['author'], c['year'])
            if k in ref_keys:
                matched_refs.add(ref_keys[k])
            else:
                hit = next((e['index'] for e in entries if c['year'] == e['year'] and c['author'] and c['author'] in e['text'].casefold()), None)
                if hit is not None:
                    matched_refs.add(hit)
                else:
                    orphan_citations.append(c['raw'])
                    errors.append(f'正文引文 "{c["raw"]}" 未在参考文献表中匹配到对应条目')
        for e in entries:
            if e['index'] not in matched_refs:
                uncited_references.append(e['index'])
                warnings.append(f'参考文献第 {e["index"]} 条可能未在正文引用（请人工复核译名/多作者变体）')

    # Detect potential different versions (e.g. preprint vs published, edition variants) of the same work
    version_warnings = []
    if len(entries) >= 2:
        try:
            import biblib
            parsed_recs = [biblib.parse_reference_to_record(e['text'], e['index']) for e in entries]
            clusters = biblib.detect_versions(parsed_recs)
            for cl in clusters:
                keys_lbl = ', '.join(m['cite_key'] for m in cl['members'])
                if any(r != 'duplicate_doi' for r in cl['reasons']):
                    version_warnings.append(cl)
                    warnings.append(f'疑似同一文献不同版本({", ".join(cl["reasons"])}): {keys_lbl}，{cl["recommendation"]}')
        except (ValueError, TypeError, KeyError, IndexError) as exc:
            warnings.append(f'文献版本识别未完成，请人工核对：{exc}')

    return dict(
        file=str(path),
        style=style,
        standard=standard,
        body_citations_count=len(num_cites) if style == 'numeric' else len(ay_cites),
        references_count=len(entries),
        orphan_citations=orphan_citations,
        uncited_references=uncited_references,
        order_violations=order_violations,
        duplicate_references=duplicates,
        version_warnings=version_warnings,
        format_issues=format_issues,
        errors=errors,
        warnings=warnings,
    )


def _clean_doi(raw):
    s = str(raw or '').strip()
    return re.sub(r'^(?:https?://(?:dx\.)?doi\.org/|doi:\s*)', '', s, flags=re.I).strip()


def _format_authors_gbt(authors):
    cleaned = [a.strip() for a in authors if a and a.strip()]
    if not cleaned:
        return ''
    cjk = any(_is_cjk(a) for a in cleaned)
    formatted = []
    for a in cleaned[:3]:
        if _is_cjk(a):
            formatted.append(re.sub(r'\s+', '', a))
        elif ',' in a:
            last, first = [x.strip() for x in a.split(',', 1)]
            initials = ''.join(p[0].upper() for p in re.split(r'[\s.-]+', first) if p)
            formatted.append(f'{last.upper()} {initials}'.strip())
        else:
            parts = a.split()
            if len(parts) >= 2:
                last = parts[-1]
                initials = ''.join(p[0].upper() for p in parts[:-1] if p)
                formatted.append(f'{last.upper()} {initials}'.strip())
            else:
                formatted.append(a.upper())
    sep = ', '
    suffix = ', 等' if cjk else ', et al'
    return sep.join(formatted) + (suffix if len(cleaned) > 3 else '')


def _to_gbt7714(rec, standard='gbt2015'):
    authors = _format_authors_gbt(rec.get('authors', []))
    title = rec.get('title', '').strip().rstrip('.')
    kind = rec.get('type', 'J')
    year = str(rec.get('year', '')).strip()
    venue = rec.get('venue', '').strip()
    vol = str(rec.get('volume', '')).strip()
    issue = str(rec.get('issue', '')).strip()
    pages = re.sub(r'\s*[-–—~]+\s*', '-', str(rec.get('pages', '')).strip())
    publisher = rec.get('publisher', '').strip()
    place = rec.get('place', '').strip()
    doi = _clean_doi(rec.get('doi', ''))
    url = rec.get('url', '').strip()

    head = f'{authors}. {title}[{kind}]. ' if authors else f'{title}[{kind}]. '
    if kind in ('J', 'J/OL'):
        vol_part = f'{vol}({issue})' if vol and issue else vol or (f'({issue})' if issue else '')
        tail = ', '.join(x for x in (venue, year, vol_part) if x)
        if pages:
            tail += f': {pages}'
        out = head + tail + '.'
    elif kind in ('M', 'M/OL', 'D', 'R'):
        pub = f'{place}: {publisher}' if place and publisher else (publisher or venue)
        tail = ', '.join(x for x in (pub, year) if x)
        if pages:
            tail += f': {pages}'
        out = head + tail + '.'
    elif kind in ('C', 'C/OL'):
        tail = ', '.join(x for x in (venue, year) if x)
        if pages:
            tail += f': {pages}'
        out = head + tail + '.'
    else:
        tail = ', '.join(x for x in (venue or publisher, year) if x)
        out = head + (tail + '.' if tail else '')
    if doi and (standard == 'gbt2025' or kind.endswith('/OL')):
        out += f' DOI:{doi}.'
    elif url and kind.endswith('/OL'):
        out += f' {url}'
    return re.sub(r'\s+', ' ', out).strip()


_LATEX_ESCAPES = [
    (r'\\"a', 'ä'), (r'\\"o', 'ö'), (r'\\"u', 'ü'), (r'\\"A', 'Ä'), (r'\\"O', 'Ö'), (r'\\"U', 'Ü'),
    (r"\\'e", 'é'), (r"\\'a", 'á'), (r"\\'o", 'ó'), (r"\\'i", 'í'), (r"\\'u", 'ú'), (r"\\'c", 'ć'),
    (r'\\`e', 'è'), (r'\\`a', 'à'), (r'\\^e', 'ê'), (r'\\^o', 'ô'), (r'\\~n', 'ñ'), (r'\\c\{c\}', 'ç'),
    (r'\\&', '&'), (r'\\%', '%'), (r'\\_', '_'), (r'\\textendash\b', '-'), (r'\\textemdash\b', '—'),
]


def _decode_bibtex_val(val):
    for pat, rep in _LATEX_ESCAPES:
        val = re.sub(pat, rep, val)
    return re.sub(r'\s+', ' ', val.replace('{', '').replace('}', '')).strip()


def _parse_bibtex(text):
    records = []
    bib_type_map = {
        'article': 'J', 'book': 'M', 'inproceedings': 'C', 'conference': 'C',
        'phdthesis': 'D', 'mastersthesis': 'D', 'techreport': 'R',
        'incollection': 'M', 'misc': 'EB/OL', 'online': 'EB/OL',
    }
    pos = 0
    while True:
        m = re.search(r'@(\w+)\s*\{\s*([^,\s]+)\s*,', text[pos:])
        if not m:
            break
        etype = m.group(1).lower()
        cite_key = m.group(2).strip()
        start = pos + m.end()
        depth = 1
        i = start
        while i < len(text) and depth > 0:
            if text[i] == '{':
                depth += 1
            elif text[i] == '}':
                depth -= 1
            i += 1
        body = text[start:i - 1]
        pos = i
        if etype in ('comment', 'preamble', 'string'):
            continue
        fields = {}
        fi = 0
        while fi < len(body):
            fm = re.search(r'(\w+)\s*=\s*', body[fi:])
            if not fm:
                break
            key = fm.group(1).lower()
            vi = fi + fm.end()
            while vi < len(body) and body[vi].isspace():
                vi += 1
            if vi >= len(body):
                break
            if body[vi] == '{':
                d = 1
                j = vi + 1
                while j < len(body) and d > 0:
                    if body[j] == '{':
                        d += 1
                    elif body[j] == '}':
                        d -= 1
                    j += 1
                val = body[vi + 1:j - 1]
                fi = j
            elif body[vi] == '"':
                j = vi + 1
                while j < len(body) and not (body[j] == '"' and body[j - 1] != '\\'):
                    j += 1
                val = body[vi + 1:j]
                fi = j + 1
            else:
                jm = re.match(r'[^,\n]+', body[vi:])
                val = jm.group(0).strip() if jm else ''
                fi = vi + (jm.end() if jm else 1)
            fields[key] = _decode_bibtex_val(val)
        authors = [a.strip() for a in re.split(r'\s+and\s+', fields.get('author', '')) if a.strip()]
        raw_file = fields.get('file', '').strip()
        pdf_path = ''
        if raw_file:
            # Handle Zotero/JabRef format like ":path/to/paper.pdf:PDF" or plain path
            for seg in raw_file.split(';'):
                parts_f = seg.split(':')
                cand = parts_f[1].strip() if len(parts_f) >= 2 and parts_f[1].strip() else seg.strip()
                if cand:
                    pdf_path = cand
                    break
        tags = [t.strip() for t in re.split(r'[,;，；]', fields.get('keywords', '')) if t.strip()]
        records.append(dict(
            cite_key=cite_key,
            type=bib_type_map.get(etype, 'Z'),
            authors=authors,
            title=fields.get('title', ''),
            venue=fields.get('journal') or fields.get('booktitle') or fields.get('school') or '',
            year=fields.get('year', ''),
            volume=fields.get('volume', ''),
            issue=fields.get('number', ''),
            pages=fields.get('pages', ''),
            publisher=fields.get('publisher', ''),
            place=fields.get('address', ''),
            doi=_clean_doi(fields.get('doi', '')),
            url=fields.get('url', ''),
            arxiv=fields.get('eprint', '') or fields.get('arxiv', ''),
            edition=fields.get('edition', ''),
            isbn=fields.get('isbn', ''),
            tags=tags,
            notes=fields.get('note', ''),
            pdf={'path': pdf_path} if pdf_path else None,
        ))
    return records


def _parse_ris(text):
    ris_type_map = {
        'JOUR': 'J', 'EJOUR': 'J/OL', 'BOOK': 'M', 'CONF': 'C', 'CPAPER': 'C',
        'THES': 'D', 'RPRT': 'R', 'STAND': 'S', 'PAT': 'P', 'ELEC': 'EB/OL',
    }
    records = []
    cur = None
    for line in text.splitlines():
        m = re.match(r'^([A-Z0-9]{2})\s{1,2}-\s*(.*)$', line)
        if not m:
            continue
        tag, val = m.group(1), m.group(2).strip()
        if tag == 'TY':
            cur = dict(type=ris_type_map.get(val, 'Z'), authors=[], title='', venue='', year='', volume='', issue='', pages='', publisher='', place='', doi='', url='', _sp='', _ep='')
        elif tag == 'ER' and cur is not None:
            if cur['_sp'] and cur['_ep']:
                cur['pages'] = f"{cur['_sp']}-{cur['_ep']}"
            elif cur['_sp']:
                cur['pages'] = cur['_sp']
            cur.pop('_sp', None)
            cur.pop('_ep', None)
            records.append(cur)
            cur = None
        elif cur is not None:
            if tag in ('AU', 'A1'):
                cur['authors'].append(val)
            elif tag in ('TI', 'T1') and not cur['title']:
                cur['title'] = val
            elif tag in ('JO', 'JF', 'T2') and not cur['venue']:
                cur['venue'] = val
            elif tag in ('PY', 'Y1') and not cur['year']:
                ym = re.search(r'(?:18|19|20)\d{2}', val)
                if ym:
                    cur['year'] = ym.group(0)
            elif tag == 'VL':
                cur['volume'] = val
            elif tag == 'IS':
                cur['issue'] = val
            elif tag == 'SP':
                cur['_sp'] = val
            elif tag == 'EP':
                cur['_ep'] = val
            elif tag == 'PB':
                cur['publisher'] = val
            elif tag == 'CY':
                cur['place'] = val
            elif tag == 'DO':
                cur['doi'] = _clean_doi(val)
            elif tag == 'UR':
                cur['url'] = val
    return records


def _parse_csl(text):
    csl_type_map = {
        'article-journal': 'J', 'book': 'M', 'paper-conference': 'C',
        'thesis': 'D', 'report': 'R', 'standard': 'S', 'patent': 'P', 'webpage': 'EB/OL',
    }
    raw = json.loads(text)
    items = raw if isinstance(raw, list) else raw.get('items', [])
    records = []
    for it in items:
        authors = []
        for a in it.get('author', []):
            if a.get('literal'):
                authors.append(a['literal'])
            elif a.get('family') and a.get('given'):
                authors.append(f"{a['family']}, {a['given']}")
            elif a.get('family'):
                authors.append(a['family'])
        issued = it.get('issued', {}).get('date-parts', [[None]])[0]
        year = str(issued[0]) if issued and issued[0] else ''
        records.append(dict(
            type=csl_type_map.get(it.get('type', ''), 'Z'),
            authors=authors,
            title=it.get('title', ''),
            venue=it.get('container-title', ''),
            year=year,
            volume=str(it.get('volume', '')),
            issue=str(it.get('issue', '')),
            pages=str(it.get('page', '')),
            publisher=it.get('publisher', ''),
            place=it.get('publisher-place', ''),
            doi=_clean_doi(it.get('DOI', '')),
            url=it.get('URL', ''),
        ))
    return records


def _parse_enw(text):
    """Parse EndNote Tagged (.enw) export format (widely used by CNKI, Wanfang, Web of Science, Scholar)."""
    enw_type_map = {
        'Journal Article': 'J', 'Book': 'M', 'Conference Paper': 'C', 'Conference Proceedings': 'C',
        'Thesis': 'D', 'Report': 'R', 'Standard': 'S', 'Patent': 'P', 'Web Page': 'EB/OL',
        'Electronic Article': 'J/OL', 'Newspaper Article': 'N',
    }
    records = []
    cur = None
    for line in text.splitlines():
        m = re.match(r'^%([0-9A-Za-z])\s+(.*)$', line)
        if not m:
            if not line.strip() and cur is not None:
                records.append(cur)
                cur = None
            continue
        tag, val = m.group(1), m.group(2).strip()
        if tag == '0':
            if cur is not None:
                records.append(cur)
            cur = dict(type=enw_type_map.get(val, 'J'), authors=[], title='', venue='', year='', volume='', issue='', pages='', publisher='', place='', doi='', url='')
        elif cur is not None:
            if tag == 'A':
                cur['authors'].append(val)
            elif tag == 'T' and not cur['title']:
                cur['title'] = val
            elif tag in ('J', 'B') and not cur['venue']:
                cur['venue'] = val
            elif tag == 'D' and not cur['year']:
                ym = re.search(r'(?:18|19|20)\d{2}', val)
                if ym:
                    cur['year'] = ym.group(0)
            elif tag == 'V':
                cur['volume'] = val
            elif tag == 'N':
                cur['issue'] = val
            elif tag == 'P':
                cur['pages'] = val
            elif tag == 'I':
                cur['publisher'] = val
            elif tag == 'C':
                cur['place'] = val
            elif tag == 'R':
                cur['doi'] = _clean_doi(val)
            elif tag == 'U':
                cur['url'] = val
    if cur is not None:
        records.append(cur)
    return records


def _parse_refworks(text):
    """Parse CNKI RefWorks tagged export format (RT/A1/T1/JF/YR/VO/IS/OP)."""
    rw_type_map = {
        'Journal Article': 'J', 'Dissertation/Thesis': 'D', 'Thesis': 'D',
        'Conference Proceedings': 'C', 'Book, Whole': 'M', 'Report': 'R',
        'Newspaper Article': 'N', 'Standard': 'S', 'Patent': 'P',
    }
    records = []
    cur = None
    for line in text.splitlines():
        m = re.match(r'^([A-Z0-9]{2})\s+(.+)$', line)
        if not m:
            if not line.strip() and cur is not None:
                records.append(cur)
                cur = None
            continue
        tag, val = m.group(1), m.group(2).strip()
        if tag == 'RT':
            if cur is not None:
                records.append(cur)
            cur = dict(type=rw_type_map.get(val, 'J'), authors=[], title='', venue='', year='', volume='', issue='', pages='', publisher='', place='', doi='', url='')
        elif cur is not None:
            if tag in ('A1', 'A2'):
                cur['authors'].extend(a.strip() for a in re.split(r'[;；]', val) if a.strip())
            elif tag == 'T1' and not cur['title']:
                cur['title'] = val
            elif tag in ('JF', 'JO', 'T2') and not cur['venue']:
                cur['venue'] = val
            elif tag == 'YR' and not cur['year']:
                ym = re.search(r'(?:18|19|20)\d{2}', val)
                if ym:
                    cur['year'] = ym.group(0)
            elif tag == 'VO':
                cur['volume'] = val
            elif tag == 'IS':
                cur['issue'] = val
            elif tag in ('OP', 'SP'):
                cur['pages'] = val if not cur['pages'] else f'{cur["pages"]}-{val}'
            elif tag == 'PB':
                cur['publisher'] = val
            elif tag == 'PP':
                cur['place'] = val
            elif tag == 'DO':
                cur['doi'] = _clean_doi(val)
            elif tag in ('LK', 'UL'):
                cur['url'] = val
    if cur is not None:
        records.append(cur)
    return records


def _extract_title_from_ref(ref_text):
    """Extract likely article/book title from a GB/T 7714 reference string."""
    cleaned = re.sub(r'^\[\d+\]\s*', '', ref_text.strip())
    m = re.search(r'[.。]\s*([^.。\[]+?)\s*\[[A-Za-z]+(?:/[A-Za-z]+)?\]', cleaned)
    if m:
        return m.group(1).strip()
    parts = re.split(r'[.。]', cleaned)
    return parts[1].strip() if len(parts) > 1 else cleaned[:80]


def title_bigrams(title: str) -> set[str]:
    text = _norm_key(title)
    if len(text) < 2:
        return {text} if text else set()
    return {text[i:i + 2] for i in range(len(text) - 1)}


def title_similarity(a: set[str], b: set[str]) -> float:
    # Character bigram Jaccard similarity for CJK and Latin titles.
    overlap = len(a & b)
    return overlap / (len(a) + len(b) - overlap) if overlap else 0.0


def _title_similarity(a: str, b: str) -> float:
    return title_similarity(title_bigrams(a), title_bigrams(b))


def _metadata_result(index, parsed, title, provider, record, requested_doi=''):
    """Only return a positive match when every required field was checked."""
    doi = _clean_doi(record.get('doi') or '')
    year = str(record.get('year') or '')
    author = record.get('author') or ''
    remote_title = record.get('title') or ''
    score = _title_similarity(title, remote_title)
    fields = {}
    issues = []

    def compare(key, left, right, equal):
        if not left or not right:
            fields[key] = 'unknown'
            issues.append(f'{key} 信息不全，需核对')
        elif equal:
            fields[key] = 'match'
        else:
            fields[key] = 'mismatch'
            issues.append(f'{key} 著录为 {left}，查询结果为 {right}')

    if requested_doi:
        compare('doi', requested_doi, doi, requested_doi.casefold() == doi.casefold())
    compare('title', title, remote_title, _norm_key(title) == _norm_key(remote_title))
    compare('year', parsed['year'][:4], year, parsed['year'][:4] == year)
    compare('first_author', parsed['author_key'], author,
            _norm_key(parsed['author_key']) == _norm_key(author))
    if 'mismatch' in fields.values():
        status = 'metadata_mismatch'
    elif 'unknown' in fields.values():
        status = 'unverified_manual_check'
    else:
        status = 'verified_doi' if requested_doi else 'verified_title'
    return dict(index=index, status=status, source=provider, doi=doi, matched_title=remote_title,
                matched_year=year, first_author=author, fields=fields, similarity=round(score,3), issues=issues)


def verify_online_entry(entry_text: str, idx: int = 1, timeout: int = 12) -> dict[str, Any]:
    """Verify a single bibliography entry online via Crossref (DOI) or OpenAlex (title)."""
    from urllib.error import HTTPError
    from urllib.parse import quote
    from urllib.request import Request, urlopen

    parsed = _parse_ref_entry(entry_text, idx)
    title = _extract_title_from_ref(parsed['text'])
    match = re.search(r'10\.\d{4,9}/[^\s，。；]+', parsed['text'])
    doi = match.group().rstrip('.,;') if match else ''
    provider = 'crossref' if doi else 'openalex'
    if not doi and len(_norm_key(title)) < 4:
        return dict(index=idx, status='unverified_manual_check', issues=['题名太短，需人工核对'])
    url = ('https://api.crossref.org/works/'+quote(doi,safe='') if doi else
           'https://api.openalex.org/works?search='+quote(title,safe='')+'&per-page=3')
    try:
        import hashlib as _hl
        import os as _os
        import time as _time
        from _version import VERSION
        cache_dir_env = _os.environ.get('CDP_CITE_CACHE', '').strip()
        cache_file = None
        if cache_dir_env:
            cdir = Path(cache_dir_env)
            cdir.mkdir(parents=True, exist_ok=True)
            cache_file = cdir / (_hl.sha256(url.encode('utf-8')).hexdigest() + '.json')
        if cache_file is not None and cache_file.is_file():
            payload = json.loads(cache_file.read_text('utf-8'))
        else:
            payload = None
            for attempt in range(3):
                try:
                    with urlopen(Request(url, headers={'User-Agent': f'course-design-paper/{VERSION}'}), timeout=timeout) as resp:
                        payload = json.load(resp)
                    break
                except HTTPError as exc:
                    if exc.code in (429, 500, 502, 503, 504) and attempt < 2:
                        try:
                            exc.close()
                        except Exception:
                            pass
                        _time.sleep(0.2 * (2 ** attempt))
                        continue
                    raise
                except TimeoutError:
                    if attempt < 2:
                        _time.sleep(0.1 * (2 ** attempt))
                        continue
                    raise
            if cache_file is not None and payload is not None:
                cache_file.write_text(json.dumps(payload, ensure_ascii=False), encoding='utf-8')
        if doi:
            msg = payload['message']
            authors = msg.get('author') or [{}]
            author = authors[0].get('family') or authors[0].get('name') or ''
            if _is_cjk(author) and authors[0].get('given'):
                author += authors[0]['given']
            date = msg.get('published') or msg.get('issued') or {}
            parts = date.get('date-parts') or [[]]
            record = dict(doi=msg.get('DOI'), title=' '.join(msg.get('title') or []),
                          year=parts[0][0] if parts[0] else '', author=author)
            return _metadata_result(idx,parsed,title,provider,record,doi)

        candidates = []
        for item in payload['results']:
            candidate = item.get('title') or item.get('display_name') or ''
            if _title_similarity(title, candidate) < 0.72:
                continue
            first = (item.get('authorships') or [{}])[0].get('author') or {}
            name = first.get('display_name') or ''
            record = dict(doi=item.get('doi'), title=candidate, year=item.get('publication_year'),
                          author=_author_key(name) if name else '')
            result = _metadata_result(idx,parsed,title,provider,record)
            if result['status']=='verified_title':
                return result
            candidates.append(result)
        if candidates:
            result = max(candidates, key=lambda x:x['similarity'])
            if result['fields']['title'] != 'match':
                result['status'] = 'unverified_manual_check'
            return result
        return dict(index=idx, status='unverified_manual_check', source=provider,
                    issues=['未找到高置信匹配，需核对出版记录或原件'])
    except HTTPError as exc:
        code = exc.code
        try:
            exc.close()
        except Exception:
            pass
        status = 'doi_not_found' if doi and code == 404 else 'lookup_unavailable'
        return dict(index=idx, status=status, source=provider, issues=[f'HTTP {code}，请另查出版记录'])
    except (OSError, ValueError, KeyError, TypeError, IndexError, AttributeError) as exc:
        return dict(index=idx, status='lookup_unavailable', source=provider, issues=[str(exc)])


def verify_online_file(path: Path, timeout: int = 12) -> dict[str, Any]:
    """Run explicit opt-in online metadata verification for every reference in ``path``."""
    _, raw_refs = _load_lines(path)
    results = [verify_online_entry(r, i, timeout=timeout) for i, r in enumerate(raw_refs, 1)]
    counts = {}
    for r in results:
        counts[r['status']] = counts.get(r['status'], 0) + 1
    blocking = [r for r in results if r['status'] in ('metadata_mismatch', 'doi_not_found')]
    pending = [r for r in results if r['status'] in ('lookup_unavailable','unverified_manual_check')]
    return dict(
        file=str(path),
        total=len(results),
        status_counts=counts,
        blocking_count=len(blocking),
        pending_count=len(pending),
        all_verified=bool(results) and not blocking and not pending,
        results=results,
    )


def read_records(path: Path, fmt: str = 'auto') -> tuple[str, list[dict[str, Any]]]:
    """Read reference records without formatting them or touching a library."""
    text = path.read_text('utf-8-sig')
    if fmt == 'auto':
        ext = path.suffix.lower()
        if ext == '.bib':
            fmt = 'bib'
        elif ext == '.ris':
            fmt = 'ris'
        elif ext == '.enw':
            fmt = 'enw'
        elif ext == '.json':
            fmt = 'csl'
        elif re.search(r'^%0\s+', text, re.M):
            fmt = 'enw'
        elif re.search(r'^RT\s+', text, re.M):
            fmt = 'refworks'
        elif '@' in text and '{' in text:
            fmt = 'bib'
        else:
            fmt = 'ris'
    parsers = {'bib': _parse_bibtex, 'ris': _parse_ris, 'csl': _parse_csl, 'enw': _parse_enw, 'refworks': _parse_refworks}
    if fmt not in parsers:
        raise ValueError('不支持的文献导入格式: ' + str(fmt))
    return fmt, parsers[fmt](text)


def import_refs(path: Path, fmt: str = 'auto', standard: str = 'gbt2015') -> dict[str, Any]:
    """Import ``.bib``/``.ris``/``.enw``/RefWorks/CSL-JSON records into formatted references, bib_records, and pending sources."""
    fmt, records = read_records(path, fmt)
    references = []
    sources = []
    use_biblib = standard not in ('gbt2015', 'gbt2025')
    if use_biblib:
        import biblib
    for rec in records:
        ref_str = biblib.format_reference(rec, style=standard) if use_biblib else _to_gbt7714(rec, standard)
        references.append(ref_str)
        src = dict(title=rec.get('title', ''), locator='', claim='', checked='pending')
        if rec.get('doi'):
            src['doi'] = rec['doi']
        if rec.get('url'):
            src['url'] = rec['url']
        elif isinstance(rec.get('pdf'), dict) and rec['pdf'].get('path'):
            src['local'] = rec['pdf']['path']
        else:
            src['local'] = ''
        sources.append(src)
    return dict(
        source_file=str(path),
        format=fmt,
        standard=standard,
        citation_format=standard,
        citation_style='author-year' if standard in ('gbt-ay', 'apa7', 'mla9') else 'numeric',
        count=len(references),
        references=references,
        bib_records=records,
        sources=sources,
        note='导入记录默认 checked=pending，须核读原文并补齐 locator 与 claim 后方可定稿',
    )


if __name__ == '__main__':
    import biblib

    ap = argparse.ArgumentParser()
    sub = ap.add_subparsers(dest='cmd', required=True)
    au = sub.add_parser('audit', help='Bidirectional citation & GB/T 7714 audit on .docx/.md/.json')
    au.add_argument('file', type=Path)
    au.add_argument('--style', choices=['auto', 'numeric', 'author-year'], default='auto')
    au.add_argument('--standard', choices=AUDIT_STANDARDS)

    im = sub.add_parser('import', help='Convert .bib/.ris/.enw/RefWorks/CSL-JSON into formatted references + pending sources')
    im.add_argument('file', type=Path)
    im.add_argument('--format', choices=['auto', 'bib', 'ris', 'csl', 'enw', 'refworks'], default='auto')
    im.add_argument('--standard', choices=biblib.STYLE_CHOICES, default='gbt2015')

    biblib.add_shared_commands(sub)

    vo = sub.add_parser('verify-online', help='Explicit opt-in online authenticity & metadata check via Crossref/OpenAlex')
    vo.add_argument('file', type=Path)
    vo.add_argument('--timeout', type=int, default=12)

    a = ap.parse_args()
    if a.cmd == 'audit':
        res = audit_file(a.file, a.style, a.standard)
        print(json.dumps(res, ensure_ascii=False, indent=2))
        raise SystemExit(int(bool(res['errors'])))
    elif a.cmd == 'verify-online':
        res = verify_online_file(a.file, timeout=a.timeout)
        print(json.dumps(res, ensure_ascii=False, indent=2))
        raise SystemExit(1 if res['blocking_count'] else 0 if res['all_verified'] else 2)
    elif a.cmd == 'import':
        print(json.dumps(import_refs(a.file, a.format, a.standard), ensure_ascii=False, indent=2))
    else:
        raise SystemExit(biblib.run_shared_command(a, cite_cli=True))

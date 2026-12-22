"""Cross-paper personal bibliography library, bidirectional BibTeX, one-click citation style switching,
version/preprint duplicate detection, PDF & page-evidence linking, and reverse citation lookup."""
from __future__ import annotations

import argparse
import hashlib
import json
import os
import re
import tempfile
from pathlib import Path
from typing import Any

import cite
from citation_tokens import NUMERIC, RICH_TOKEN, iter_text, numbers, transform_draft_text
import evidence as ev_mod

SCHEMA_ID = 'course-design-paper:biblib:v1'
STYLE_CHOICES = ('gbt2015', 'gbt2025', 'gbt-ay', 'apa7', 'ieee', 'mla9')
AUTHOR_YEAR_STYLES = {'gbt-ay', 'apa7', 'mla9'}

_BIB_TYPE_REVERSE = {
    'J': 'article', 'J/OL': 'article',
    'M': 'book', 'M/OL': 'book',
    'C': 'inproceedings', 'C/OL': 'inproceedings',
    'D': 'phdthesis', 'D/OL': 'phdthesis',
    'R': 'techreport', 'R/OL': 'techreport',
    'EB/OL': 'misc', 'S': 'misc', 'P': 'misc', 'N': 'misc', 'Z': 'misc',
}

_ARXIV_RE = re.compile(r'(?:arXiv:|arxiv\.org/(?:abs|pdf)/)(\d{4}\.\d{4,5}(?:v\d+)?|[a-z\-]+/\d{7})', re.I)


def _atomic_write_json(path: Path, obj: Any) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    payload = (json.dumps(obj, ensure_ascii=False, indent=2) + '\n').encode('utf-8')
    tmp = None
    try:
        with tempfile.NamedTemporaryFile(dir=path.parent, delete=False) as fp:
            tmp = Path(fp.name)
            fp.write(payload)
        os.replace(tmp, path)
    finally:
        if tmp is not None:
            tmp.unlink(missing_ok=True)


def _load_lib(lib_path: Path) -> dict[str, Any]:
    if not lib_path.is_file():
        raise FileNotFoundError(f'个人文献库不存在: {lib_path}（可先运行 biblib.py init {lib_path}）')
    data = json.loads(lib_path.read_text('utf-8-sig'))
    if not isinstance(data, dict) or not isinstance(data.get('entries'), dict):
        raise ValueError('无效的个人文献库文件格式')
    return data


def init_library(lib_path: Path, *, overwrite: bool = False) -> dict[str, Any]:
    """Create a reusable local personal bibliography library JSON."""
    if lib_path.exists() and not overwrite:
        raise FileExistsError(f'文献库已存在: {lib_path}')
    data = {'schema': SCHEMA_ID, 'entries': {}}
    _atomic_write_json(lib_path, data)
    return {'library': str(lib_path), 'entries': 0}


def _extract_arxiv(rec: dict[str, Any]) -> str:
    for field in (rec.get('arxiv', ''), rec.get('eprint', ''), rec.get('url', ''), rec.get('venue', ''), rec.get('doi', '')):
        m = _ARXIV_RE.search(str(field or ''))
        if m:
            return m.group(1)
        if '10.48550/arXiv.' in str(field or ''):
            return str(field).split('arXiv.', 1)[1].strip()
    return ''


def _make_cite_key(rec: dict[str, Any], existing: set[str]) -> str:
    raw_key = str(rec.get('cite_key') or '').strip()
    if raw_key and re.fullmatch(r'[A-Za-z0-9_:\-]+', raw_key) and raw_key not in existing:
        return raw_key
    authors = rec.get('authors') or []
    first = authors[0] if authors else 'anon'
    if cite._is_cjk(first):
        slug = re.sub(r'[^\w\u4e00-\u9fff]+', '', first)[:4] or 'ref'
        # Keep cite keys ASCII-safe when possible by hashing CJK surname or transliterating simply
        base_auth = f'zh{hashlib.sha1(slug.encode("utf-8")).hexdigest()[:4]}'
    else:
        auth_k = cite._author_key(first)
        base_auth = re.sub(r'[^a-z0-9]+', '', auth_k.lower()) or 'anon'
    year = re.sub(r'\D+', '', str(rec.get('year') or ''))[:4] or 'nd'
    title_words = re.findall(r'[A-Za-z]{3,}', str(rec.get('title') or ''))
    stop = {'the', 'and', 'for', 'with', 'from', 'using', 'based', 'study', 'analysis', 'towards', 'via'}
    tw = next((w.lower() for w in title_words if w.lower() not in stop), '')
    base = f'{base_auth}{year}{("_" + tw[:10]) if tw else ""}'
    cand = base
    suffix = 97
    while cand in existing:
        cand = f'{base}{chr(suffix)}' if suffix <= 122 else f'{base}_{suffix - 122}'
        suffix += 1
    return cand


def _normalize_record(rec: dict[str, Any], existing_keys: set[str] | None = None) -> dict[str, Any]:
    existing = existing_keys or set()
    out: dict[str, Any] = {
        'cite_key': _make_cite_key(rec, existing),
        'type': str(rec.get('type') or 'J').strip() or 'J',
        'authors': [str(a).strip() for a in (rec.get('authors') or []) if str(a).strip()],
        'title': str(rec.get('title') or '').strip().rstrip('.'),
        'venue': str(rec.get('venue') or '').strip(),
        'year': str(rec.get('year') or '').strip(),
        'volume': str(rec.get('volume') or '').strip(),
        'issue': str(rec.get('issue') or '').strip(),
        'pages': re.sub(r'\s*[-–—~]+\s*', '-', str(rec.get('pages') or '').strip()),
        'publisher': str(rec.get('publisher') or '').strip(),
        'place': str(rec.get('place') or '').strip(),
        'doi': cite._clean_doi(rec.get('doi', '')),
        'url': str(rec.get('url') or '').strip(),
        'arxiv': _extract_arxiv(rec),
        'edition': str(rec.get('edition') or '').strip(),
        'isbn': str(rec.get('isbn') or '').strip(),
        'tags': list(dict.fromkeys(str(t).strip() for t in (rec.get('tags') or []) if str(t).strip())),
        'notes': str(rec.get('notes') or '').strip(),
        'pdf': rec.get('pdf') if isinstance(rec.get('pdf'), dict) else None,
        'evidence': list(rec.get('evidence') or []),
        'aliases': list(rec.get('aliases') or []),
    }
    return out


# ---------------- Multi-style citation formatters ----------------

def _split_en_name(name: str) -> tuple[str, list[str]]:
    name = name.strip()
    if ',' in name:
        last, first = [x.strip() for x in name.split(',', 1)]
        givens = [p for p in re.split(r'[\s.]+', first) if p]
        return last, givens
    parts = [p for p in name.split() if p]
    if len(parts) >= 2:
        return parts[-1], parts[:-1]
    return name, []


def _fmt_authors_apa(authors: list[str]) -> str:
    cleaned = [a.strip() for a in authors if a.strip()]
    if not cleaned:
        return ''
    cjk = any(cite._is_cjk(a) for a in cleaned)
    formatted = []
    for a in cleaned:
        if cite._is_cjk(a):
            formatted.append(re.sub(r'\s+', '', a))
        else:
            last, givens = _split_en_name(a)
            inits = ' '.join(f'{g[0].upper()}.' for g in givens if g)
            formatted.append(f'{last}, {inits}'.strip(', '))
    if len(formatted) == 1:
        return formatted[0]
    if len(formatted) == 2:
        return f'{formatted[0]}, & {formatted[1]}' if not cjk else f'{formatted[0]}, {formatted[1]}'
    if len(formatted) <= 20:
        return ', '.join(formatted[:-1]) + (', & ' if not cjk else ', ') + formatted[-1]
    return ', '.join(formatted[:19]) + ', ... ' + formatted[-1]


def _fmt_authors_ieee(authors: list[str]) -> str:
    cleaned = [a.strip() for a in authors if a.strip()]
    if not cleaned:
        return ''
    formatted = []
    for a in cleaned[:6]:
        if cite._is_cjk(a):
            formatted.append(re.sub(r'\s+', '', a))
        else:
            last, givens = _split_en_name(a)
            inits = ' '.join(f'{g[0].upper()}.' for g in givens if g)
            formatted.append(f'{inits} {last}'.strip())
    if len(cleaned) > 6:
        return formatted[0] + ' et al.'
    if len(formatted) == 1:
        return formatted[0]
    if len(formatted) == 2:
        return f'{formatted[0]} and {formatted[1]}'
    return ', '.join(formatted[:-1]) + ', and ' + formatted[-1]


def _fmt_authors_mla(authors: list[str]) -> str:
    cleaned = [a.strip() for a in authors if a.strip()]
    if not cleaned:
        return ''
    if len(cleaned) >= 3:
        first = cleaned[0]
        if not cite._is_cjk(first):
            last, givens = _split_en_name(first)
            first = f'{last}, {" ".join(givens)}'.strip(', ')
        return f'{first}, et al.'
    if len(cleaned) == 2:
        a1, a2 = cleaned
        if not cite._is_cjk(a1):
            last, givens = _split_en_name(a1)
            a1 = f'{last}, {" ".join(givens)}'.strip(', ')
        if not cite._is_cjk(a2):
            last, givens = _split_en_name(a2)
            a2 = f'{" ".join(givens)} {last}'.strip()
        return f'{a1}, and {a2}'
    a1 = cleaned[0]
    if not cite._is_cjk(a1):
        last, givens = _split_en_name(a1)
        a1 = f'{last}, {" ".join(givens)}'.strip(', ')
    return a1


def format_reference(rec: dict[str, Any], style: str = 'gbt2015') -> str:
    """Render a structured bibliography record into any supported academic citation format."""
    if style not in STYLE_CHOICES:
        raise ValueError(f'不支持的引用格式 {style}，可选：{", ".join(STYLE_CHOICES)}')
    if style in ('gbt2015', 'gbt2025'):
        return cite._to_gbt7714(rec, standard=style)

    authors = rec.get('authors') or []
    title = str(rec.get('title') or '').strip().rstrip('.')
    kind = str(rec.get('type') or 'J').strip()
    year = str(rec.get('year') or '').strip()
    venue = str(rec.get('venue') or '').strip()
    vol = str(rec.get('volume') or '').strip()
    issue = str(rec.get('issue') or '').strip()
    pages = re.sub(r'\s*[-–—~]+\s*', '-', str(rec.get('pages') or '').strip())
    publisher = str(rec.get('publisher') or '').strip()
    place = str(rec.get('place') or '').strip()
    doi = cite._clean_doi(rec.get('doi', ''))
    url = str(rec.get('url') or '').strip()

    if style == 'gbt-ay':
        auth_s = cite._format_authors_gbt(authors)
        head = f'{auth_s}, {year}. ' if auth_s and year else (f'{auth_s}. ' if auth_s else '')
        body = f'{title}[{kind}]. '
        if kind in ('J', 'J/OL'):
            vp = f'{vol}({issue})' if vol and issue else (vol or (f'({issue})' if issue else ''))
            tail = ', '.join(x for x in (venue, vp) if x)
            if pages:
                tail += f': {pages}'
            out = head + body + tail + '.'
        elif kind in ('M', 'M/OL', 'D', 'R'):
            pub = f'{place}: {publisher}' if place and publisher else (publisher or venue)
            tail = pub + (f': {pages}' if pages and pub else '')
            out = head + body + (tail + '.' if tail else '')
        else:
            tail = venue or publisher
            if pages and tail:
                tail += f': {pages}'
            out = head + body + (tail + '.' if tail else '')
        if doi:
            out += f' DOI:{doi}.'
        elif url and kind.endswith('/OL'):
            out += f' {url}'
        return re.sub(r'\s+', ' ', out).strip()

    if style == 'apa7':
        auth_s = _fmt_authors_apa(authors)
        yr = f'({year}).' if year else '(n.d.).'
        head = f'{auth_s} {yr} {title}.' if auth_s else f'{title}. {yr}'
        if kind in ('J', 'J/OL'):
            vp = f'{vol}({issue})' if vol and issue else vol
            parts = [x for x in (venue, vp, pages) if x]
            tail = ', '.join(parts) + '.' if parts else ''
        elif kind in ('M', 'M/OL'):
            tail = f'{publisher}.' if publisher else ''
        elif kind in ('C', 'C/OL'):
            tail = f'In {venue}' + (f' (pp. {pages})' if pages else '') + '.' if venue else ''
        else:
            tail = f'{venue or publisher}.' if (venue or publisher) else ''
        link_part = f'https://doi.org/{doi}' if doi else url
        return re.sub(r'\s+', ' ', ' '.join(x for x in (head, tail, link_part) if x)).strip()

    if style == 'ieee':
        auth_s = _fmt_authors_ieee(authors)
        parts = []
        if auth_s:
            parts.append(auth_s)
        if kind in ('M', 'M/OL'):
            parts.append(title)
            if publisher:
                parts.append(f'{place}: {publisher}' if place else publisher)
            if year:
                parts.append(year)
        else:
            parts.append(f'"{title},"')
            if venue:
                parts.append(f'in {venue}' if kind in ('C', 'C/OL') else venue)
            if vol:
                parts.append(f'vol. {vol}')
            if issue:
                parts.append(f'no. {issue}')
            if pages:
                parts.append(f'pp. {pages}')
            if year:
                parts.append(year)
        out = ', '.join(parts).replace(',",', ',"') + '.'
        if doi:
            out += f' doi: {doi}.'
        elif url:
            out += f' [Online]. Available: {url}'
        return re.sub(r'\s+', ' ', out).strip()

    # mla9
    auth_s = _fmt_authors_mla(authors)
    head = f'{auth_s}. ' if auth_s else ''
    t_part = f'{title}. ' if kind in ('M', 'M/OL') else f'"{title}." '
    details = []
    if venue:
        details.append(venue)
    elif publisher:
        details.append(publisher)
    if vol:
        details.append(f'vol. {vol}')
    if issue:
        details.append(f'no. {issue}')
    if year:
        details.append(year)
    if pages:
        details.append(f'pp. {pages}')
    out = head + t_part + (', '.join(details) + '.' if details else '')
    if doi:
        out += f' https://doi.org/{doi}.'
    elif url:
        out += f' {url}.'
    return re.sub(r'\s+', ' ', out).strip()


def format_inline_author_year(rec: dict[str, Any], style: str = 'gbt-ay', page: str = '') -> str:
    """Format an in-text parenthetical citation like (张三等, 2024) or (Smith et al., 2024, p. 12)."""
    authors = [a.strip() for a in (rec.get('authors') or []) if a.strip()]
    year = str(rec.get('year') or 'n.d.').strip() or 'n.d.'
    cjk = any(cite._is_cjk(a) for a in authors)
    if not authors:
        who = (rec.get('title') or 'Anon')[:12]
    elif len(authors) == 1:
        who = re.sub(r'\s+', '', authors[0]) if cjk else _split_en_name(authors[0])[0]
    elif len(authors) == 2:
        if cjk:
            a0 = re.sub(r'\s+', '', authors[0])
            a1 = re.sub(r'\s+', '', authors[1])
            who = f'{a0}和{a1}'
        else:
            sep = ' & ' if style == 'apa7' else ' and '
            who = f'{_split_en_name(authors[0])[0]}{sep}{_split_en_name(authors[1])[0]}'
    else:
        if cjk:
            a0 = re.sub(r'\s+', '', authors[0])
            who = f'{a0}等'
        else:
            who = f'{_split_en_name(authors[0])[0]} et al.'
    if style == 'mla9':
        core = f'{who} {page}'.strip() if page else who
        return f'({core})'
    page_part = f', {page}' if page else ''
    return f'({who}, {year}{page_part})'


# ---------------- Bidirectional BibTeX export & reverse parsing ----------------

def _escape_bibtex(val: str) -> str:
    s = str(val or '')
    for ch, rep in (('&', r'\&'), ('%', r'\%'), ('_', r'\_'), ('#', r'\#')):
        s = s.replace(ch, rep)
    return s


def export_bibtex(records: list[dict[str, Any]]) -> str:
    """Export structured bibliography records to standard BibTeX (.bib) text."""
    existing: set[str] = set()
    chunks = []
    for rec in records:
        key = _make_cite_key(rec, existing)
        existing.add(key)
        btype = _BIB_TYPE_REVERSE.get(str(rec.get('type') or 'J').upper(), 'misc')
        fields = []
        if rec.get('authors'):
            fields.append(('author', ' and '.join(rec['authors'])))
        if rec.get('title'):
            fields.append(('title', f"{{{_escape_bibtex(rec['title'])}}}"))
        if rec.get('venue'):
            vkey = 'booktitle' if btype == 'inproceedings' else ('school' if btype == 'phdthesis' else 'journal')
            fields.append((vkey, _escape_bibtex(rec['venue'])))
        if rec.get('year'):
            fields.append(('year', str(rec['year'])))
        if rec.get('volume'):
            fields.append(('volume', str(rec['volume'])))
        if rec.get('issue'):
            fields.append(('number', str(rec['issue'])))
        if rec.get('pages'):
            fields.append(('pages', str(rec['pages']).replace('-', '--')))
        if rec.get('publisher'):
            fields.append(('publisher', _escape_bibtex(rec['publisher'])))
        if rec.get('place'):
            fields.append(('address', _escape_bibtex(rec['place'])))
        if rec.get('edition'):
            fields.append(('edition', _escape_bibtex(rec['edition'])))
        if rec.get('doi'):
            fields.append(('doi', rec['doi']))
        if rec.get('url'):
            fields.append(('url', rec['url']))
        if rec.get('arxiv'):
            fields.append(('eprint', rec['arxiv']))
            fields.append(('archivePrefix', 'arXiv'))
        if rec.get('isbn'):
            fields.append(('isbn', rec['isbn']))
        if rec.get('tags'):
            fields.append(('keywords', ', '.join(rec['tags'])))
        pdf_info = rec.get('pdf')
        if isinstance(pdf_info, dict) and pdf_info.get('path'):
            fields.append(('file', f":{pdf_info['path']}:PDF"))
        if rec.get('notes'):
            fields.append(('note', _escape_bibtex(rec['notes'])))

        lines = [f'@{btype}{{{key},']
        for k, v in fields:
            val_str = v if (k == 'title' and v.startswith('{') and v.endswith('}')) else f'{{{v}}}'
            lines.append(f'  {k} = {val_str},')
        lines.append('}')
        chunks.append('\n'.join(lines))
    return '\n\n'.join(chunks) + ('\n' if chunks else '')


def parse_reference_to_record(ref_text: str, idx: int = 1) -> dict[str, Any]:
    """Best-effort structured parser for a GB/T 7714 reference string."""
    cleaned = re.sub(r'^\[\d+\]\s*', '', str(ref_text or '').strip())
    m_type = re.search(r'\[([A-Za-z]+(?:/[A-Za-z]+)?)\]', cleaned)
    kind = m_type.group(1).upper() if m_type else 'J'
    head = cleaned[:m_type.start()].strip() if m_type else cleaned
    tail = cleaned[m_type.end():].strip().lstrip('.。').strip() if m_type else ''

    # Split head into authors + title
    parts = re.split(r'[.。]\s*', head, maxsplit=1)
    if len(parts) == 2:
        auth_raw, title = parts[0].strip(), parts[1].strip()
    else:
        auth_raw, title = '', parts[0].strip()
    # Strip trailing year in author-year style ("张三, 2024")
    yr_from_auth = ''
    m_ay = re.search(r'[,，]\s*((?:18|19|20)\d{2}[a-z]?)$', auth_raw)
    if m_ay:
        yr_from_auth = m_ay.group(1)
        auth_raw = auth_raw[:m_ay.start()].strip()
    authors = [
        a.strip() for a in re.split(r'[,，、;；]+', auth_raw)
        if a.strip() and not re.fullmatch(r'(?:等|et\s+al\.?)', a.strip(), re.I)
    ]

    doi_m = re.search(r'(?:doi:\s*|https?://(?:dx\.)?doi\.org/)(10\.\d{4,9}/[^\s，。；]+)', tail, re.I)
    doi = doi_m.group(1).rstrip('.,;') if doi_m else ''
    url_m = re.search(r'(https?://\S+)', tail)
    url = url_m.group(1).rstrip('.,;') if url_m and 'doi.org' not in url_m.group(1).lower() else ''
    tail_clean = re.sub(r'(?:DOI:\s*\S+|https?://\S+)', '', tail, flags=re.I).strip().rstrip('.')

    yr_m = re.search(r'(?<!\d)((?:18|19|20)\d{2})(?!\d)', tail_clean)
    year = yr_m.group(1) if yr_m else yr_from_auth
    pages_m = re.search(r':\s*(\d+(?:\s*[-–—]\s*\d+)?)', tail_clean)
    pages = re.sub(r'\s*[-–—]\s*', '-', pages_m.group(1)) if pages_m else ''
    vi_m = re.search(r'(\d+)\s*\((\d+[^)]*)\)', tail_clean)
    volume = vi_m.group(1) if vi_m else ''
    issue = vi_m.group(2) if vi_m else ''

    venue = ''
    publisher = ''
    place = ''
    if kind in ('M', 'M/OL', 'D', 'R'):
        pub_part = re.split(r'[,，]\s*(?:18|19|20)\d{2}', tail_clean)[0].strip()
        if ':' in pub_part or '：' in pub_part:
            place, publisher = [x.strip() for x in re.split(r'[:：]', pub_part, maxsplit=1)]
        else:
            publisher = pub_part
    else:
        venue = re.split(r'[,，]\s*(?:(?:18|19|20)\d{2}|\d+\s*\()', tail_clean)[0].strip()

    return _normalize_record({
        'cite_key': f'ref{idx}',
        'type': kind,
        'authors': authors,
        'title': title,
        'venue': venue,
        'year': year,
        'volume': volume,
        'issue': issue,
        'pages': pages,
        'publisher': publisher,
        'place': place,
        'doi': doi,
        'url': url,
    })


# ---------------- Same-work different-version detection ----------------

def _is_preprint(rec: dict[str, Any]) -> bool:
    blob = ' '.join(str(rec.get(k) or '') for k in ('venue', 'url', 'doi', 'arxiv', 'type')).lower()
    return bool(rec.get('arxiv')) or any(w in blob for w in ('arxiv', 'preprint', 'biorxiv', 'medrxiv', 'ssrn', 'corr'))


def _strip_edition(title: str) -> str:
    return re.sub(r'[（(]?\s*(?:第[0-9一二三四五六七八九十]+版|\d+(?:st|nd|rd|th)\s+ed\.?|revised\s+edition)\s*[）)]?', '', title, flags=re.I).strip()


def detect_versions(entries: list[dict[str, Any]]) -> list[dict[str, Any]]:
    """Identify clusters of bibliography entries that represent different versions or duplicates of the same work."""
    n = len(entries)
    parent = list(range(n))
    reasons = [set() for _ in entries]
    # Normalize each record once. DOI and arXiv identity take priority over author spelling.
    dois = [cite._clean_doi(r.get('doi', '')).lower() for r in entries]
    arxiv = [_extract_arxiv(r) for r in entries]
    arxiv_ids = [value.split('v')[0] for value in arxiv]
    authors = [cite._norm_key(cite._author_key((r.get('authors') or [''])[0])) for r in entries]
    titles = [cite.title_bigrams(_strip_edition(r.get('title', ''))) for r in entries]
    preprints = [_is_preprint(r) for r in entries]

    def find(x: int) -> int:
        while parent[x] != x:
            parent[x] = parent[parent[x]]
            x = parent[x]
        return x

    def union(a: int, b: int, reason: str) -> None:
        ra, rb = find(a), find(b)
        if ra != rb:
            parent[rb] = ra
            reasons[ra].update(reasons[rb])
        reasons[ra].add(reason)

    for i in range(n):
        for j in range(i + 1, n):
            if dois[i] and dois[i] == dois[j]:
                union(i, j, 'duplicate_doi')
                continue
            if arxiv_ids[i] and arxiv_ids[i] == arxiv_ids[j]:
                union(i, j, 'duplicate_arxiv')
                continue
            if authors[i] and authors[j] and authors[i] != authors[j]:
                continue
            sim = cite.title_similarity(titles[i], titles[j])
            if sim < 0.82:
                continue
            a, b = entries[i], entries[j]
            if preprints[i] != preprints[j]:
                union(i, j, 'preprint_vs_published')
            elif (a.get('edition') or b.get('edition')) and a.get('edition') != b.get('edition'):
                union(i, j, 'edition_variant')
            elif a.get('year') and b.get('year') and a.get('year') != b.get('year'):
                try:
                    if abs(int(str(a['year'])[:4]) - int(str(b['year'])[:4])) <= 5:
                        union(i, j, 'edition_or_year_variant')
                except ValueError:
                    union(i, j, 'edition_or_year_variant')
            elif sim >= 0.9:
                union(i, j, 'duplicate_title_author')

    groups: dict[int, list[int]] = {}
    for idx in range(n):
        groups.setdefault(find(idx), []).append(idx)

    clusters = []
    for root, members in groups.items():
        if len(members) < 2:
            continue
        # Rank canonical preference: peer-reviewed non-preprint > has DOI > newer year > richer fields
        def _rank(idx: int) -> tuple[int, int, int, int]:
            e = entries[idx]
            try:
                yr = int(str(e.get('year') or '0')[:4])
            except ValueError:
                yr = 0
            richness = sum(bool(e.get(k)) for k in ('venue', 'volume', 'issue', 'pages', 'publisher', 'pdf'))
            return (not preprints[idx], bool(dois[idx]), yr, richness)

        canonical_idx = max(members, key=_rank)
        clusters.append({
            'reasons': sorted(reasons[root]),
            'canonical_key': entries[canonical_idx].get('cite_key') or f'ref{canonical_idx + 1}',
            'members': [
                {
                    'cite_key': entries[m].get('cite_key') or f'ref{m + 1}',
                    'title': entries[m].get('title', ''),
                    'year': entries[m].get('year', ''),
                    'venue': entries[m].get('venue', ''),
                    'doi': entries[m].get('doi', ''),
                    'arxiv': arxiv[m],
                    'is_preprint': preprints[m],
                }
                for m in members
            ],
            'recommendation': '建议保留正式发表版（含 DOI/卷期页码）并合并预印本或旧版本条目',
        })
    return clusters


# ---------------- Library CRUD, PDF linking, & Draft export ----------------

def import_to_library(lib_path: Path, src_path: Path, fmt: str = 'auto', tags: list[str] | None = None) -> dict[str, Any]:
    """Import records from .bib/.ris/.enw/RefWorks/CSL-JSON into the personal library."""
    lib = _load_lib(lib_path) if lib_path.is_file() else {'schema': SCHEMA_ID, 'entries': {}}
    _, raw_records = cite.read_records(src_path, fmt)

    added, skipped = [], []
    existing_keys = set(lib['entries'])
    existing_dois = {cite._clean_doi(e.get('doi', '')).lower(): k for k, e in lib['entries'].items() if e.get('doi')}
    existing_titles = {(cite._norm_key(e.get('title', '')), str(e.get('year', ''))): k for k, e in lib['entries'].items() if e.get('title')}

    for rec in raw_records:
        if tags:
            rec = dict(rec, tags=list(rec.get('tags') or []) + list(tags))
        doi_low = cite._clean_doi(rec.get('doi', '')).lower()
        tkey = (cite._norm_key(rec.get('title', '')), str(rec.get('year', '')))
        if doi_low and doi_low in existing_dois:
            skipped.append({'reason': 'duplicate_doi', 'existing_key': existing_dois[doi_low], 'title': rec.get('title', '')})
            continue
        if tkey[0] and tkey in existing_titles:
            skipped.append({'reason': 'duplicate_title_year', 'existing_key': existing_titles[tkey], 'title': rec.get('title', '')})
            continue
        norm_rec = _normalize_record(rec, existing_keys)
        k = norm_rec['cite_key']
        lib['entries'][k] = norm_rec
        existing_keys.add(k)
        if doi_low:
            existing_dois[doi_low] = k
        if tkey[0]:
            existing_titles[tkey] = k
        added.append(k)

    _atomic_write_json(lib_path, lib)
    versions = detect_versions(list(lib['entries'].values()))
    return {
        'library': str(lib_path),
        'added_count': len(added),
        'added_keys': added,
        'skipped': skipped,
        'total_entries': len(lib['entries']),
        'version_alerts': versions,
    }


def search_library(lib_path: Path, query: str = '', tag: str = '', year: str = '') -> list[dict[str, Any]]:
    lib = _load_lib(lib_path)
    q = query.strip().casefold()
    t = tag.strip().casefold()
    y = year.strip()
    hits = []
    for k, e in lib['entries'].items():
        if y and str(e.get('year', '')) != y:
            continue
        if t and not any(t in str(x).casefold() for x in e.get('tags', [])):
            continue
        if q:
            hay = ' '.join([
                k, e.get('title', ''), ' '.join(e.get('authors', [])),
                e.get('venue', ''), e.get('doi', ''), e.get('notes', ''), ' '.join(e.get('tags', [])),
            ]).casefold()
            if q not in hay:
                continue
        hits.append({
            'cite_key': k,
            'type': e.get('type'),
            'authors': e.get('authors'),
            'title': e.get('title'),
            'year': e.get('year'),
            'venue': e.get('venue'),
            'doi': e.get('doi'),
            'has_pdf': bool(e.get('pdf')),
            'evidence_count': len(e.get('evidence', [])),
            'tags': e.get('tags', []),
        })
    return hits


def link_pdf(
    lib_path: Path,
    cite_key: str,
    pdf_path: Path,
    *,
    locator: str = '',
    pdf_page: int | None = None,
    quote: str = '',
) -> dict[str, Any]:
    """Attach a local PDF file to a library entry and optionally verify a page-level verbatim quote."""
    lib = _load_lib(lib_path)
    if cite_key not in lib['entries']:
        raise KeyError(f'文献库中不存在条目: {cite_key}')
    pdf_abs = pdf_path.resolve()
    if not pdf_abs.is_file():
        raise FileNotFoundError(f'PDF 文件不存在: {pdf_abs}')
    raw = pdf_abs.read_bytes()
    sha = hashlib.sha256(raw).hexdigest()
    page_count = None
    if pdf_abs.suffix.lower() == '.pdf':
        try:
            import pypdfium2 as pdfium
            with pdfium.PdfDocument(raw) as doc:
                page_count = len(doc)
        except Exception:
            page_count = None

    lib_dir = lib_path.resolve().parent
    stored_path = pdf_abs.relative_to(lib_dir).as_posix() if pdf_abs.is_relative_to(lib_dir) else str(pdf_abs)
    entry = lib['entries'][cite_key]
    entry['pdf'] = {'path': stored_path, 'sha256': sha, 'pages': page_count}

    ev_result = None
    if quote.strip():
        v = ev_mod.verify_quote_in_file(pdf_abs, quote.strip(), pdf_page)
        if not v.get('found'):
            raise ValueError(f'原文摘录核验失败: {v.get("reason")}')
        ev_item = {
            'locator': locator or (f'PDF第{v.get("page")}页' if v.get('page') else ''),
            'pdf_page': v.get('page') or pdf_page,
            'quote': quote.strip(),
            'verified': True,
            'sha256': v['sha256'],
        }
        entry.setdefault('evidence', []).append(ev_item)
        ev_result = ev_item

    _atomic_write_json(lib_path, lib)
    return {'cite_key': cite_key, 'pdf': entry['pdf'], 'verified_evidence': ev_result}


def verify_library_evidence(lib_path: Path, cite_key: str | None = None) -> dict[str, Any]:
    """Verify attached PDF hashes and every stored quote/page anchor in the personal library."""
    lib = _load_lib(lib_path)
    lib_dir = lib_path.resolve().parent
    keys = [cite_key] if cite_key else list(lib['entries'])
    checked = 0
    errors = []
    for k in keys:
        if k not in lib['entries']:
            errors.append(f'未找到条目 {k}')
            continue
        e = lib['entries'][k]
        pdf_info = e.get('pdf')
        if not pdf_info:
            continue
        p = Path(pdf_info['path'])
        abs_p = p if p.is_absolute() else (lib_dir / p).resolve()
        if not abs_p.is_file():
            errors.append(f'{k}: 关联 PDF 不存在 ({pdf_info["path"]})')
            continue
        cur_sha = hashlib.sha256(abs_p.read_bytes()).hexdigest()
        if pdf_info.get('sha256') and cur_sha != pdf_info['sha256']:
            errors.append(f'{k}: 关联 PDF 哈希已变化，请重新核验原件')
            continue
        checked += 1
        for idx, ev in enumerate(e.get('evidence', []), 1):
            q = ev.get('quote', '')
            if not q:
                continue
            v = ev_mod.verify_quote_in_file(abs_p, q, ev.get('pdf_page'))
            if not v.get('found'):
                errors.append(f'{k} 证据#{idx}: {v.get("reason")}')
    return {'ok': not errors, 'checked_pdfs': checked, 'errors': errors}


def export_for_draft(lib_path: Path, keys: list[str], style: str = 'gbt2015') -> dict[str, Any]:
    """Export selected library entries into draft-ready references, sources, bib_records, and session bib_pool."""
    lib = _load_lib(lib_path)
    references, sources, bib_records = [], [], []
    bib_pool: dict[str, Any] = {}
    for k in keys:
        if k not in lib['entries']:
            raise KeyError(f'文献库缺少键: {k}')
        rec = lib['entries'][k]
        ref_str = format_reference(rec, style=style)
        references.append(ref_str)
        bib_records.append(rec)
        ev0 = (rec.get('evidence') or [{}])[0]
        src: dict[str, Any] = {
            'title': rec.get('title', ''),
            'locator': ev0.get('locator', ''),
            'claim': '',
            'checked': 'pending',
        }
        if rec.get('doi'):
            src['doi'] = rec['doi']
        if rec.get('url'):
            src['url'] = rec['url']
        if isinstance(rec.get('pdf'), dict) and rec['pdf'].get('path'):
            src['local'] = rec['pdf']['path']
            if rec['pdf'].get('sha256'):
                src['sha256'] = rec['pdf']['sha256']
        if ev0.get('quote'):
            src['quote'] = ev0['quote']
        if ev0.get('pdf_page') is not None:
            src['pdf_page'] = ev0['pdf_page']
        sources.append(src)
        bib_pool[k] = {'reference': ref_str, 'source': src, 'record': rec}
    return {
        'style': style,
        'citation_format': style,
        'citation_style': 'author-year' if style in AUTHOR_YEAR_STYLES else 'numeric',
        'references': references,
        'sources': sources,
        'bib_records': bib_records,
        'bib_pool': bib_pool,
    }


# ---------------- One-click citation style switching on a draft JSON ----------------

def switch_draft_style(
    draft_path: Path,
    to_style: str,
    *,
    lib_path: Path | None = None,
    output_path: Path | None = None,
    overwrite: bool = False,
) -> dict[str, Any]:
    """Switch a draft JSON's bibliography & in-text citations to another citation format in one step."""
    if to_style not in STYLE_CHOICES:
        raise ValueError(f'不支持的目标格式: {to_style}')
    d = json.loads(draft_path.read_text('utf-8-sig'))
    refs = d.get('references', [])
    if not refs:
        raise ValueError('草稿中没有参考文献可供切换')

    lib_entries = _load_lib(lib_path)['entries'] if lib_path else {}
    records: list[dict[str, Any]] = []
    if isinstance(d.get('bib_records'), list) and len(d['bib_records']) == len(refs):
        records = [dict(r) for r in d['bib_records']]
    else:
        for idx, r_str in enumerate(refs, 1):
            parsed = parse_reference_to_record(r_str, idx)
            # Enrich from personal library when DOI or title matches
            hit = None
            if parsed.get('doi'):
                hit = next((e for e in lib_entries.values() if cite._clean_doi(e.get('doi', '')).lower() == parsed['doi'].lower()), None)
            if not hit and parsed.get('title'):
                nk = cite._norm_key(parsed['title'])
                hit = next((e for e in lib_entries.values() if cite._norm_key(e.get('title', '')) == nk), None)
            records.append(dict(hit) if hit else parsed)

    old_mode = d.get('citation_style', 'numeric')
    new_mode = 'author-year' if to_style in AUTHOR_YEAR_STYLES else 'numeric'

    new_refs = [format_reference(rec, style=to_style) for rec in records]
    # Match complete author tokens, never a substring of the whole parenthesis.
    # Each token may identify multiple records (same author/year or MLA surname).
    old_format = d.get('citation_format')
    formats = [old_format] if old_format in AUTHOR_YEAR_STYLES else ['gbt-ay', 'apa7']
    lookup: dict[str, set[int]] = {}
    if old_mode == 'author-year':
        for i, rec in enumerate(records, 1):
            for fmt in formats:
                token = format_inline_author_year(rec, fmt)[1:-1]
                lookup.setdefault(token.casefold(), set()).add(i)

    def render(ids: list[int]) -> str:
        if new_mode == 'numeric':
            return '[' + ','.join(map(str, ids)) + ']'
        return '(' + '; '.join(format_inline_author_year(records[i - 1], to_style)[1:-1] for i in ids) + ')'

    def replace_numeric(m: re.Match) -> str:
        ids = numbers(m.group(), len(records))
        if any(i > len(records) for i in ids):
            raise ValueError(f'引文 {m.group()} 超出参考文献数量 {len(records)}，请先核对编号')
        return render(ids) if ids else m.group()

    def replace_group(m: re.Match) -> str:
        parts = re.split(r'[;；]', m.group()[1:-1])
        hits = [lookup.get(part.strip().replace('，', ',').casefold(), set()) for part in parts]
        if not any(hits):
            return m.group()
        if any(len(hit) != 1 for hit in hits):
            raise ValueError(f'无法唯一匹配整组引文 {m.group()}，请核对作者与年份')
        return render([next(iter(hit)) for hit in hits])

    if old_mode != new_mode or (new_mode == 'author-year' and old_format != to_style):
        pattern = NUMERIC if old_mode == 'numeric' else re.compile(r'[（(][^()（）]+[）)]')
        replace = replace_numeric if old_mode == 'numeric' else replace_group

        def rewrite(text: str) -> str:
            # Keep inline equations such as {math:x[1]} literal.
            pieces = []
            start = 0
            for token in RICH_TOKEN.finditer(text):
                if token.group().startswith('{math:'):
                    pieces.extend((pattern.sub(replace, text[start:token.start()]), token.group()))
                    start = token.end()
            return ''.join(pieces) + pattern.sub(replace, text[start:])

        transform_draft_text(d, rewrite)

    d['references'] = new_refs
    d['bib_records'] = records
    d['citation_style'] = new_mode
    d['citation_format'] = to_style

    if output_path:
        if output_path.exists() and not overwrite:
            raise FileExistsError(f'目标文件已存在: {output_path}（如需覆盖请加 --overwrite）')
        _atomic_write_json(output_path, d)

    return {
        'from_mode': old_mode,
        'to_style': to_style,
        'to_mode': new_mode,
        'references_count': len(new_refs),
        'output': str(output_path) if output_path else None,
        'references': new_refs,
    }


# ---------------- Reverse citation lookup (backlinks) ----------------

def reverse_lookup(target: Path, *, ref_filter: str | None = None) -> dict[str, Any]:
    """Reverse-lookup which chapters, paragraphs, and claims cite each reference.
    Supports draft.json, a session workspace directory, .docx, or .md."""
    target = Path(target)
    entries: list[dict[str, Any]] = []
    chapters_texts: list[tuple[str, str, str]] = []  # (chapter_title, location, text)
    claims_list: list[dict[str, Any]] = []
    mode = 'numeric'

    if target.is_dir() and (target / 'manifest.json').is_file():
        manifest = json.loads((target / 'manifest.json').read_text('utf-8-sig'))
        pool = json.loads((target / 'bib_pool.json').read_text('utf-8-sig'))
        numbered = manifest.get('numbered_keys') or list(pool)
        mode = manifest.get('base', {}).get('citation_style', 'numeric')
        for idx, k in enumerate(pool, 1):
            item = pool[k]
            entries.append({
                'index': idx,
                'cite_key': k,
                'reference': item.get('reference', ''),
                'source': item.get('source', {}),
                'legacy_num': (numbered.index(k) + 1) if k in numbered else None,
            })
        for ch in manifest.get('chapters', []):
            cdata = json.loads((target / ch['file']).read_text('utf-8-sig'))
            ch_title = cdata.get('title', f'第{ch["id"]}章')
            for b_idx, blk in enumerate(cdata.get('blocks', []), 1):
                for line in iter_text(blk):
                    chapters_texts.append((ch_title, f'{ch["file"]}#block{b_idx}', line))
            for cl in cdata.get('claims', []):
                claims_list.append(dict(cl, _chapter=ch_title))
    elif target.suffix.lower() == '.json':
        d = json.loads(target.read_text('utf-8-sig'))
        mode = d.get('citation_style', 'numeric')
        refs = d.get('references', [])
        sources = d.get('sources', [])
        bib_recs = d.get('bib_records', [])
        for idx, r in enumerate(refs, 1):
            rec = bib_recs[idx - 1] if idx - 1 < len(bib_recs) else parse_reference_to_record(r, idx)
            entries.append({
                'index': idx,
                'cite_key': rec.get('cite_key') or f'ref{idx}',
                'reference': r,
                'source': sources[idx - 1] if idx - 1 < len(sources) else {},
                'parsed': cite._parse_ref_entry(r, idx),
            })
        cur_ch = '未分章'
        for scope, blks in (('blocks', d.get('blocks', [])), ('appendix', d.get('appendix', []))):
            for b_idx, blk in enumerate(blks, 1):
                if isinstance(blk, dict) and 'h' in blk and int(blk.get('level', 1)) == 1:
                    cur_ch = blk['h']
                    continue
                for line in iter_text(blk):
                    chapters_texts.append((cur_ch, f'{scope}[{b_idx}]', line))
        for fn_i, fn in enumerate(d.get('footnotes', []), 1):
            chapters_texts.append(('脚注', f'footnotes[{fn_i}]', str(fn)))
        claims_list = list(d.get('claims', []))
    else:
        body_lines, raw_refs = cite._load_lines(target)
        parsed_refs = [cite._parse_ref_entry(r, i) for i, r in enumerate(raw_refs, 1)]
        num_cites = cite._extract_numeric_citations(body_lines)
        ay_cites = cite._extract_author_year_citations(body_lines)
        mode = 'numeric' if (num_cites or (raw_refs and raw_refs[0].startswith('['))) else ('author-year' if ay_cites else 'numeric')
        for pr in parsed_refs:
            entries.append({
                'index': pr['index'],
                'cite_key': f'ref{pr["index"]}',
                'reference': pr['text'],
                'source': {},
                'parsed': pr,
            })
        cur_ch = '正文'
        for p_idx, line in enumerate(body_lines, 1):
            if re.match(r'^(?:第?[0-9一二三四五六七八九十]+[章.、．\s　]+)\S', line) and len(line) <= 40:
                cur_ch = line
            chapters_texts.append((cur_ch, f'段落{p_idx}', line))

    results = []
    for e in entries:
        idx = e['index']
        ck = e['cite_key']
        if ref_filter:
            rf = ref_filter.strip().lstrip('@')
            if rf != str(idx) and rf != ck:
                continue
        parsed = e.get('parsed') or cite._parse_ref_entry(e['reference'], idx)
        mentions = []
        chapters_seen: list[str] = []
        for ch_title, loc, text in chapters_texts:
            matched = False
            if re.search(rf'\[@[^\]\n]*\b{re.escape(ck)}\b', text):
                matched = True
            elif mode == 'numeric':
                target_num = e.get('legacy_num', idx)
                if target_num is not None:
                    for tok in NUMERIC.findall(text):
                        if target_num in numbers(tok):
                            matched = True
                            break
            else:
                if parsed['author_key'] and parsed['year']:
                    for c in cite._extract_author_year_citations([text]):
                        if c['author'] == parsed['author_key'] and c['year'] == parsed['year']:
                            matched = True
                            break
            if matched:
                if ch_title not in chapters_seen:
                    chapters_seen.append(ch_title)
                mentions.append({'chapter': ch_title, 'location': loc, 'excerpt': text[:100]})

        linked_claims = []
        for cl_i, cl in enumerate(claims_list, 1):
            c_ids = cl.get('cite_ids') or []
            c_keys = cl.get('cite_keys') or []
            c_txt = cl.get('text', '')
            hit_claim = (
                idx in c_ids
                or ck in c_keys
                or (e.get('legacy_num') is not None and e['legacy_num'] in c_ids)
                or (e.get('source', {}).get('claim') and e['source']['claim'] in c_txt)
            )
            if not hit_claim and not c_ids and not c_keys and c_txt:
                for m in mentions:
                    if c_txt in m['excerpt'] or m['excerpt'][:40] in c_txt:
                        hit_claim = True
                        break
            if hit_claim:
                linked_claims.append({
                    'claim_index': cl_i,
                    'chapter': cl.get('_chapter'),
                    'basis': cl.get('basis'),
                    'text': c_txt[:100],
                })

        src = e.get('source') or {}
        results.append({
            'index': idx,
            'cite_key': ck,
            'reference': e['reference'][:120],
            'citation_count': len(mentions),
            'chapters': chapters_seen,
            'mentions': mentions,
            'claims': linked_claims,
            'evidence_link': {
                'checked': src.get('checked'),
                'locator': src.get('locator'),
                'pdf_page': src.get('pdf_page'),
                'local': src.get('local') or src.get('local_id') or src.get('url'),
            },
        })

    return {
        'target': str(target),
        'mode': mode,
        'total_references': len(results),
        'uncited_keys': [r['cite_key'] for r in results if r['citation_count'] == 0],
        'backlinks': results,
    }


def load_records(source: Path, keys: list[str] | None = None) -> list[dict[str, Any]]:
    """Read a library, structured draft, or legacy bibliography in original order."""
    raw = json.loads(source.read_text('utf-8-sig'))
    entries = raw.get('entries')
    if isinstance(entries, dict):
        return [entries[k] for k in (keys or entries)]
    return raw.get('bib_records') or [
        parse_reference_to_record(r, i) for i, r in enumerate(raw.get('references', []), 1)
    ]


def write_bibtex(source: Path, output: Path | None, keys: list[str] | None = None) -> None:
    records = load_records(source, keys)
    text = export_bibtex(records)
    if output:
        output.write_text(text, encoding='utf-8')
        print(json.dumps({'written': str(output), 'count': len(records)}, ensure_ascii=False))
    else:
        print(text, end='')


def add_shared_commands(sub) -> None:
    """Register commands available under both the bib and cite entry points."""
    p_exp = sub.add_parser('export-bib', help='Export library or draft.json to a standard BibTeX (.bib) file')
    p_exp.add_argument('source', type=Path, help='biblib.json or draft.json')
    p_exp.add_argument('--keys', nargs='*', help='Optional subset of cite_keys')
    p_exp.add_argument('--output', type=Path)

    p_sw = sub.add_parser('switch', help='One-click switch citation style of a draft.json')
    p_sw.add_argument('draft', type=Path)
    p_sw.add_argument('--to', choices=STYLE_CHOICES, required=True)
    p_sw.add_argument('--lib', type=Path)
    p_sw.add_argument('--output', type=Path)
    p_sw.add_argument('--overwrite', action='store_true')

    p_bl = sub.add_parser('backlinks', help='Reverse lookup: which chapters and claims cite each reference')
    p_bl.add_argument('target', type=Path, help='draft.json, session workspace dir, .docx, or .md')
    p_bl.add_argument('--ref', help='Optional reference index (e.g. 1) or cite_key')

    p_dv = sub.add_parser('detect-versions', help='Detect preprints vs published versions and duplicate editions')
    p_dv.add_argument('source', type=Path, help='biblib.json or draft.json')


def run_shared_command(a, *, cite_cli=False) -> int:
    if a.cmd == 'export-bib':
        write_bibtex(a.source, a.output, a.keys)
        return 0
    if a.cmd == 'switch':
        result = switch_draft_style(a.draft, a.to, lib_path=a.lib, output_path=a.output, overwrite=a.overwrite)
    elif a.cmd == 'backlinks':
        if not cite_cli:
            import sys as _sys
            print('提示: `bib backlinks` 已收敛至 `cite backlinks`，请优先使用 `python scripts/run.py cite backlinks ...`', file=_sys.stderr)
        result = reverse_lookup(a.target, ref_filter=a.ref)
    elif a.cmd == 'detect-versions':
        records = load_records(a.source)
        # Preserve the two public JSON schemas.
        result = {'file': str(a.source)} if cite_cli else {'source': str(a.source), 'checked': len(records)}
        result['version_clusters'] = detect_versions(records)
    else:
        raise ValueError(a.cmd)
    print(json.dumps(result, ensure_ascii=False, indent=2))
    return 0


def main() -> int:
    ap = argparse.ArgumentParser(description='Personal reusable bibliography library & citation workflow CLI.')
    sub = ap.add_subparsers(dest='cmd', required=True)

    p_init = sub.add_parser('init', help='Create a new personal bibliography library JSON')
    p_init.add_argument('library', type=Path)
    p_init.add_argument('--overwrite', action='store_true')

    p_imp = sub.add_parser('import', help='Import .bib/.ris/.enw/RefWorks/CSL-JSON into the library')
    p_imp.add_argument('library', type=Path)
    p_imp.add_argument('source', type=Path)
    p_imp.add_argument('--format', choices=['auto', 'bib', 'ris', 'csl', 'enw', 'refworks'], default='auto')
    p_imp.add_argument('--tag', action='append', default=[])

    p_sea = sub.add_parser('search', help='Search entries in the personal bibliography library')
    p_sea.add_argument('library', type=Path)
    p_sea.add_argument('--query', default='')
    p_sea.add_argument('--tag', default='')
    p_sea.add_argument('--year', default='')

    p_pdf = sub.add_parser('link-pdf', help='Link a local PDF and optional verified page quote to an entry')
    p_pdf.add_argument('library', type=Path)
    p_pdf.add_argument('cite_key')
    p_pdf.add_argument('pdf', type=Path)
    p_pdf.add_argument('--locator', default='')
    p_pdf.add_argument('--pdf-page', type=int)
    p_pdf.add_argument('--quote', default='')

    p_ver = sub.add_parser('verify-evidence', help='Verify linked PDF hashes and stored verbatim quotes')
    p_ver.add_argument('library', type=Path)
    p_ver.add_argument('--key')

    p_dr = sub.add_parser('export-draft', help='Pull selected cite_keys from library into draft references/sources')
    p_dr.add_argument('library', type=Path)
    p_dr.add_argument('--keys', nargs='+', required=True)
    p_dr.add_argument('--style', choices=STYLE_CHOICES, default='gbt2015')

    add_shared_commands(sub)
    a = ap.parse_args()
    if a.cmd == 'init':
        result = init_library(a.library, overwrite=a.overwrite)
    elif a.cmd == 'import':
        result = import_to_library(a.library, a.source, a.format, a.tag)
    elif a.cmd == 'search':
        result = search_library(a.library, a.query, a.tag, a.year)
    elif a.cmd == 'link-pdf':
        result = link_pdf(a.library, a.cite_key, a.pdf, locator=a.locator, pdf_page=a.pdf_page, quote=a.quote)
    elif a.cmd == 'verify-evidence':
        result = verify_library_evidence(a.library, a.key)
    elif a.cmd == 'export-draft':
        result = export_for_draft(a.library, a.keys, a.style)
    else:
        return run_shared_command(a)
    print(json.dumps(result, ensure_ascii=False, indent=2))
    return int(a.cmd == 'verify-evidence' and not result['ok'])


if __name__ == '__main__':
    raise SystemExit(main())

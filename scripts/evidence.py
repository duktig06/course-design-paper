"""Local evidence inventory, verbatim quote verification, and claim-to-source audit.

All checks run offline and read-only by default. Only the explicit ``doi`` subcommand
performs a network request (to the public Crossref Works API).
"""
from __future__ import annotations

import argparse
import base64
import hashlib
import json
import os
import re
from decimal import Decimal
from io import BytesIO
from pathlib import Path
from typing import Any, Iterator

from citation_tokens import NUMERIC, numbers

MAX_INDEX_FILE_BYTES = 20_000_000
MAX_ARCHIVE_UNCOMPRESSED_BYTES = 250_000_000
INDEX_EXTENSIONS = frozenset(
    '.py .java .kt .c .cc .cpp .h .js .ts .jsx .tsx .vue .go .rs .sql .m .r .ipynb '
    '.csv .log .png .jpg .md .txt .cs .php .html .css .scss .swift .dart .rb .sh '
    '.toml .yaml .yml .proto .graphql'.split()
)
SKIP_DIRS = frozenset({'target', 'build', 'dist', 'node_modules', '__pycache__', 'venv', 'vendor', 'coverage'})
SECRET_FILENAME_RE = re.compile(r'secret|password|credential|private.key|token', re.I)
SYMBOL_RE = re.compile(
    r'\b(?:class|def|function|interface|func|CREATE\s+TABLE(?:\s+IF\s+NOT\s+EXISTS)?)\s+[`"]?([\w.]+)',
    re.I,
)
QUANTITY = re.compile(
    r'(?<![\d.])([+-]?\d+(?:\.\d+)?)\s*(百分点|%|％|毫秒|秒|分钟|小时|天|人|份|个|例|条|次|倍|年|[a-zA-Z]+)?'
)
# Standard codes, cryptographic/protocol/version tokens whose embedded digits are identifiers, not measured quantities
STANDARD_OR_ALGO_RE = re.compile(
    r'\b(?:'
    r'(?:GB(?:/T)?|ISO(?:/IEC)?|IEEE|RFC|FIPS|NIST|ANSI|IEC|ITU-T|W3C|DIN|ASTM|YD/T|SJ/T)\s*[A-Za-z]*\d+(?:[.\-–/]\d+)*'
    r'|(?:SHA|MD|AES|DES|RSA|ECDSA|HMAC|PBKDF|CRC|UTF|ASCII|Base|IPv|TLS|SSL|SSH|OAuth|JWT|HTTP|HTTPS|TCP|UDP|REST|SQL|HTML|CSS|ECMAScript|ES|SQLite|Python|Node\.js|Java|GCC|Clang|Linux|Windows|macOS)[\s/-]*(?:v?\d+(?:\.[xX\d]+)*)'
    r'|(?:SM[2349]|X\.509|PKCS#\d+|5G|4G|Wi-?Fi\s*\d+)'
    r')\b',
    re.I,
)


def read(path: Path) -> Any:
    """Read and parse a UTF-8 (with optional BOM) JSON file."""
    return json.loads(path.read_text('utf-8-sig'))


def digest(raw: bytes) -> str:
    """Return the hex SHA-256 digest of ``raw`` bytes."""
    return hashlib.sha256(raw).hexdigest()


def norm(text: str) -> str:
    """Normalize ``text`` by stripping punctuation/whitespace and case-folding."""
    return re.sub(r'[\W_]+', '', text.casefold())


def inventory(root: Path) -> Iterator[dict[str, Any]]:
    """Walk ``root`` and yield SHA-256 fingerprints, code symbols, and notebook cell summaries.

    Hidden files/directories, symlinks, common build/venv directories, and files whose
    names resemble credentials are automatically skipped.
    """
    if not root.is_dir():
        raise ValueError('请指定有效项目目录')

    for base, dirs, files in os.walk(root):
        dirs[:] = sorted(
            name for name in dirs
            if not name.startswith('.') and name not in SKIP_DIRS and not (Path(base) / name).is_symlink()
        )
        for name in sorted(files):
            path = Path(base) / name
            if path.is_symlink() or not path.is_file() or name.startswith('.') or SECRET_FILENAME_RE.search(name):
                continue
            if path.suffix.lower() not in INDEX_EXTENSIONS:
                continue

            row: dict[str, Any] = {'file': path.relative_to(root).as_posix(), 'bytes': path.stat().st_size}
            if row['bytes'] > MAX_INDEX_FILE_BYTES:
                row['review'] = '大文件未索引'
                yield row
                continue

            raw = path.read_bytes()
            row['sha256'] = digest(raw)
            if path.suffix == '.ipynb':
                cells = json.loads(raw.decode('utf-8-sig'))['cells']
                row['cells'] = [
                    {
                        'cell': idx,
                        'execution': cell.get('execution_count'),
                        'outputs': [out.get('output_type') for out in cell.get('outputs', [])],
                    }
                    for idx, cell in enumerate(cells, 1)
                    if cell.get('cell_type') == 'code'
                ]
            elif path.suffix.lower() not in ('.png', '.jpg', '.csv', '.log'):
                symbols: list[tuple[int, str]] = []
                for line_no, line in enumerate(raw.decode('utf-8', 'replace').splitlines(), 1):
                    match = SYMBOL_RE.search(line)
                    if match:
                        symbols.append((line_no, match[1]))
                row['symbols'] = symbols
            yield row


def notebook(path: Path, out: Path) -> None:
    """Extract existing text, traceback, and PNG outputs from a Jupyter ``.ipynb`` into ``out``."""
    out.mkdir(parents=True, exist_ok=False)
    for cell_idx, cell in enumerate(read(path)['cells'], 1):
        for out_idx, output in enumerate(cell.get('outputs', []), 1):
            stem = f'cell-{cell_idx}-output-{out_idx}'
            data = output.get('data', {})
            if 'image/png' in data:
                png_bytes = base64.b64decode(''.join(data['image/png']))
                if not png_bytes.startswith(b'\x89PNG\r\n\x1a\n'):
                    raise ValueError('无效 PNG')
                (out / (stem + '.png')).write_bytes(png_bytes)
            text = output.get('text') or data.get('text/plain') or output.get('traceback')
            if text:
                rendered = '\n'.join(text) if output.get('traceback') else ''.join(text)
                (out / (stem + '.txt')).write_text(rendered, 'utf-8')


def clean_doi(code: Any) -> str:
    """Strip ``https://doi.org/`` or ``doi:`` prefixes from a DOI string."""
    return re.sub(r'^(?:https?://(?:dx\.)?doi\.org/|doi:\s*)', '', str(code or '').strip(), flags=re.I).strip()


def doi(code: str) -> dict[str, Any]:
    """Query public Crossref Works metadata for a single DOI (explicit network opt-in)."""
    from urllib.parse import quote
    from urllib.request import Request, urlopen

    cleaned = clean_doi(code)
    if not re.fullmatch(r'10\.\d{4,9}/[^\s]+', cleaned):
        raise ValueError('请输入单条 DOI')
    req = Request(
        'https://api.crossref.org/works/' + quote(cleaned, safe=''),
        headers={'User-Agent': f'course-design-paper/{__import__("_version").VERSION}'},
    )
    with urlopen(req, timeout=15) as resp:
        msg = json.load(resp)['message']
    if msg['DOI'].lower() != cleaned.lower():
        raise ValueError('DOI 返回不匹配')
    return {
        key: msg.get(key)
        for key in ('DOI', 'title', 'author', 'container-title', 'published', 'volume', 'issue', 'page', 'URL')
    }


def _source_segments(raw: bytes, ext: str, pdf_page: int | None = None) -> Iterator[tuple[int | None, str]]:
    """Yield ``(page_number_or_None, text)`` segments from the exact fingerprinted bytes."""
    if ext in ('.txt', '.md', '.csv', '.tsv', '.json', '.html'):
        yield None, raw.decode('utf-8-sig', errors='replace')
    elif ext == '.docx':
        from zipfile import ZipFile
        from docx import Document

        with ZipFile(BytesIO(raw)) as archive:
            if sum(item.file_size for item in archive.infolist()) > MAX_ARCHIVE_UNCOMPRESSED_BYTES:
                raise ValueError('原件解压体积过大，请分段核验')
        doc = Document(BytesIO(raw))
        for p in doc.paragraphs:
            yield None, p.text
        for table in doc.tables:
            for row in table.rows:
                for cell in row.cells:
                    yield None, cell.text
    elif ext == '.pdf':
        import pypdfium2 as pdf

        with pdf.PdfDocument(raw) as doc:
            if pdf_page is not None and (type(pdf_page) is not int or not 1 <= pdf_page <= len(doc)):
                raise ValueError('PDF 物理页超出范围')
            pages = range(len(doc)) if pdf_page is None else [pdf_page - 1]
            for page_idx in pages:
                page = doc[page_idx]
                try:
                    text_page = page.get_textpage()
                    try:
                        text = text_page.get_text_bounded()
                    finally:
                        text_page.close()
                finally:
                    page.close()
                yield page_idx + 1, text
    else:
        raise ValueError('暂不支持提取该格式文本 ' + ext)


def verify_quote_in_file(src_path: Path, quote: str, pdf_page: int | None = None) -> dict[str, Any]:
    """Verify that ``quote`` appears verbatim (ignoring whitespace) inside a local file.

    Checks within a single PDF page, Word paragraph, or table cell and returns the file
    SHA-256 (and matched 1-based PDF page when applicable).
    """
    compact_quote = re.sub(r'\s+', '', quote)
    if len(compact_quote) < 6:
        return {'found': False, 'reason': '原文摘录 quote 至少需要 6 个非空字符'}
    try:
        raw = src_path.read_bytes()
        for page, text in _source_segments(raw, src_path.suffix.lower(), pdf_page):
            if compact_quote in re.sub(r'\s+', '', text):
                result: dict[str, Any] = {'found': True, 'sha256': digest(raw)}
                if page is not None:
                    result['page'] = page
                return result
    except Exception as exc:
        return {'found': False, 'reason': '无法读取原件 ' + str(exc)}
    return {'found': False, 'reason': '在指定本地原件中未检索到该原文摘录 quote'}


def quantities(text: str) -> dict[tuple[Decimal, str], str]:
    """Extract normalized ``(numeric_value, unit) -> raw_token`` pairs outside citations and standard/algo codes."""
    cleaned = STANDARD_OR_ALGO_RE.sub(' ', NUMERIC.sub('', text))
    values: dict[tuple[Decimal, str], str] = {}
    for match in QUANTITY.finditer(cleaned):
        unit = (match[2] or '').replace('％', '%')
        values[(Decimal(match[1]), unit)] = match.group().strip()
    return values


def validate_local(
    source: dict[str, Any],
    index: int,
    base_dir: Path | None,
    errors: list[str],
    review: list[str],
) -> dict[str, Any] | None:
    """Validate a declared local source file and its verbatim quote against ``base_dir``.

    Catalogue-only labels (non-file identifiers) remain manual review items. Any declared
    file path must stay inside ``base_dir``, exist on disk, and contain ``source['quote']``.
    """
    local = source.get('local', '').strip()
    quote = source.get('quote', '').strip()
    label = f'文献{index}'
    if source.get('checked') != 'fulltext':
        return None
    if not local:
        review.append(label + '未提供本地原件，请人工对照原文与著录')
        return None

    path = Path(local)
    folder = Path(base_dir).resolve() if base_dir is not None else None
    file_exts = {'.pdf', '.docx', '.doc', '.txt', '.md', '.csv', '.tsv', '.json', '.html', '.xlsx', '.png', '.jpg', '.jpeg'}
    is_file_ref = path.is_absolute() or path.suffix.lower() in file_exts or '/' in local or '\\' in local
    if not is_file_ref and not (folder and (folder / path).is_file()):
        review.append(label + '仅提供馆藏标识，请人工核读原文')
        return None
    if not folder:
        errors.append(label + '缺少原件基准目录')
        return None

    try:
        resolved = (folder / path).resolve()
        if not resolved.is_relative_to(folder):
            errors.append(label + '本地原件须位于草稿目录内')
            return None
        if not resolved.is_file():
            errors.append(label + '本地原件不存在 ' + local)
            return None
        if not quote:
            errors.append(label + '缺少本地原文摘录 quote')
            return None
        result = verify_quote_in_file(resolved, quote, source.get('pdf_page'))
    except Exception as exc:
        errors.append(label + '本地原件读取失败 ' + str(exc))
        return None

    if not result['found']:
        errors.append(label + '原文摘录核验失败 ' + result['reason'])
        return None
    if source.get('sha256') and source['sha256'] != result['sha256']:
        errors.append(label + '原件版本与记录不一致')
        return None
    if source.get('pdf_page') is not None and result.get('page') != source['pdf_page']:
        errors.append(label + '摘录与指定 PDF 物理页不符')
        return None
    return result


def validate(
    d: dict[str, Any],
    doc: Any,
    errors: list[str],
    review: list[str],
    base_dir: Path | None = None,
    *,
    verified_bindings: dict[str, dict[str, Any]] | None = None,
    ctx: Any = None,
) -> dict[str, Any]:
    """Validate draft ``claims`` and ``sources`` against the rendered DOCX body text.

    Verifies stage completeness, source/reference parity, local verbatim quotes,
    same-paragraph citation binding, numerical quantity consistency against verified quotes,
    and flags unsupported overclaims for human review.
    """
    from docx.oxml.ns import qn
    from docx.table import Table
    from quality import main_paragraphs

    refs: list[str] = d.get('references', [])
    main_ps = list(main_paragraphs(doc, d, ctx=ctx))
    _sn = ctx.style_name if ctx is not None else (lambda p: p.style.name)
    _pt = ctx.para_text if ctx is not None else (lambda p: p.text)
    lines = [_pt(p) for _, p in main_ps if _sn(p) != 'Heading 1']

    if main_ps:
        first_el = main_ps[0][1]._p
        last_el = main_ps[-1][1]._p
        in_range = False
        for child in doc._element.body:
            if child is first_el:
                in_range = True
            if in_range and child.tag == qn('w:tbl'):
                tbl = Table(child, doc)
                for row in tbl.rows:
                    for cell in row.cells:
                        if cell.text.strip():
                            lines.append(cell.text.strip())
            if child is last_el:
                break

    full = '\n'.join(lines)
    rows: list[dict[str, Any]] = d.get('sources', [])

    if d.get('stage') not in ('plan', 'draft', 'complete'):
        errors.append('缺少或无法识别 stage，按待核验稿处理')
    if d.get('stage') == 'complete' and not d.get('claims'):
        errors.append('缺少主要结论与证据对照')
    if (d.get('stage') == 'complete' or 'sources' in d) and len(rows) != len(refs):
        errors.append('引文核验记录数量不符')
    if refs and not rows:
        review.append('未记录逐条引文来源，需核验原文')

    verified: dict[str, dict[str, Any]] = {}
    author_year = d.get('citation_style') == 'author-year'
    if author_year:
        from cite import _extract_author_year_citations, _parse_ref_entry
        by_author = {}
        for index, ref in enumerate(refs, 1):
            entry = _parse_ref_entry(ref, index)
            key = (entry['author_key'], entry['year'])
            if key in by_author:
                errors.append(f'著者与年份相同，无法区分文献 {by_author[key]} 和 {index}，请标注年份后缀')
            by_author[key] = index
    citations: list[tuple[str, set[int]]] = []
    for line in lines:
        try:
            if author_year:
                keys = ((c['author'], c['year']) for c in _extract_author_year_citations([line]))
                ids = {by_author[key] for key in keys if key in by_author}
            else:
                ids = {n for token in NUMERIC.findall(line) for n in numbers(token)}
        except ValueError as exc:
            errors.append(str(exc))
            ids = set()
        citations.append((line, ids))

    seen: set[str] = set()
    for i, (ref_text, src) in enumerate(zip(refs, rows), 1):
        loc = src.get('locator', '').strip()
        title = norm(src.get('title', ''))
        raw_doi = clean_doi(src.get('doi', ''))
        key = raw_doi.lower() or title
        if not title or title not in norm(ref_text) or key in seen:
            errors.append(f'文献{i}题名不匹配或记录重复')
        seen.add(key)

        online = re.fullmatch(r'https?://[^/\s]+(?:/[^\s]*)?', src.get('url', ''))
        local_ref = src.get('local', '').strip()
        if not loc or not (online or local_ref or src.get('local_id', '').strip()) or src.get('checked') != 'fulltext':
            errors.append(f'文献{i}须核读原文并注明来源与位置')

        local_res = validate_local(src, i, base_dir, errors, review)
        if local_res:
            verified[str(i)] = local_res

        claim_text = src.get('claim', '').strip()
        if not claim_text or not any(claim_text in line and i in ids for line, ids in citations):
            errors.append(f'文献{i}论点与引文位置不符')

        if raw_doi and not re.fullmatch(r'10\.\d{4,9}/[^\s]+', raw_doi):
            errors.append(f'文献{i} DOI 格式不符')

    for i, claim in enumerate(d.get('claims', []), 1):
        c_text = claim.get('text', '').strip()
        c_evidence = claim.get('evidence', '').strip()
        c_basis = claim.get('basis')
        if (
            not c_text
            or not any(c_text in line for line in lines)
            or not c_evidence
            or c_basis not in ('run', 'source', 'literature', 'provided', 'derivation')
        ):
            errors.append(f'论点{i}缺少正文定位或依据')

        if c_basis == 'literature':
            cite_ids = claim.get('cite_ids')
            matches = [ids for line, ids in citations if c_text and c_text in line and ids]
            if cite_ids is not None:
                if (
                    not isinstance(cite_ids, list)
                    or not cite_ids
                    or not all(type(n) is int and 1 <= n <= len(refs) for n in cite_ids)
                ):
                    errors.append(f'文献论点{i}的 cite_ids 须为有效文献编号列表')
                    continue
                if not any(set(cite_ids) <= ids for ids in matches):
                    errors.append(f'文献论点{i}未在同段引用指定文献 {cite_ids}')
                    continue
            elif not matches:
                errors.append(f'文献论点{i}缺少同段引文')
                continue
            elif len(set.union(*matches)) == 1:
                cite_ids = list(matches[0])
            else:
                review.append(f'文献论点{i}存在多个候选来源，请指定 cite_ids')
                continue

            values = quantities(claim['text'])
            if values and cite_ids:
                grounded = [n for n in cite_ids if str(n) in verified]
                supported: set[tuple[Decimal, str]] = set()
                for n in grounded:
                    supported.update(quantities(rows[n - 1]['quote']))
                missing = [raw for key, raw in values.items() if key not in supported]
                if missing:
                    message = f'文献论点{i}的数值或单位 {missing} 未在已核原文摘录中找到，请核对文献 {cite_ids} 或记录推导'
                    if len(grounded) == len(cite_ids):
                        errors.append(message)
                    else:
                        review.append(message)

        if c_basis == 'source' and re.search(r'实测|测试通过|显著提高', claim.get('text', '')):
            errors.append(f'论点{i}不能从源码推断实测结果')
        if c_basis == 'run' and not all(claim.get(k) is not None and str(claim[k]).strip() for k in ('input', 'output')):
            errors.append(f'实测论点{i}缺输入或输出')

    for para_line in full.splitlines():
        if re.search(r'显著提升|显著提高|完全解决|绝对安全|全部通过|大幅提升|远优于', para_line):
            review.append('核对比较条件、量化依据与适用范围 ' + para_line[:50])

    if verified_bindings is None and d.get('data_bindings'):
        from citation_tokens import _load_data_bindings
        try:
            _, _, verified_bindings = _load_data_bindings(d, base_dir)
        except ValueError as exc:
            errors.append('数据绑定核验失败: ' + str(exc))

    return {
        'sources': len(rows),
        'claims': len(d.get('claims', [])),
        'verified_local': verified,
        'verified_bindings': verified_bindings or {},
        'scope': '核对本地摘录、数据绑定哈希、数值与位置，因果、指标口径及语义需核读',
    }


def cited(line: str, n: int) -> bool:
    """Return ``True`` if numeric citation ``n`` appears inside ``line``."""
    return any(n in numbers(token) for token in NUMERIC.findall(line))


def main() -> None:
    """CLI entrypoint for local inventory, notebook extraction, quote check, and DOI lookup."""
    parser = argparse.ArgumentParser(description='Local evidence inventory and verification utilities.')
    modes = parser.add_subparsers(dest='cmd', required=True)
    modes.add_parser('index', help='Index source files, symbols, and SHA-256 digests').add_argument('root', type=Path)

    nb = modes.add_parser('notebook', help='Extract existing text/PNG outputs from a .ipynb file')
    nb.add_argument('file', type=Path)
    nb.add_argument('out', type=Path)

    modes.add_parser('doi', help='Query public Crossref metadata for a single DOI').add_argument('code')

    vq = modes.add_parser('verify-source', help='Verify a verbatim quote inside a local PDF/DOCX/MD/TXT source')
    vq.add_argument('source_file', type=Path)
    vq.add_argument('quote')
    vq.add_argument('--pdf-page', type=int)

    args = parser.parse_args()
    if args.cmd == 'notebook':
        notebook(args.file, args.out)
    elif args.cmd == 'verify-source':
        res = verify_quote_in_file(args.source_file, args.quote, args.pdf_page)
        print(json.dumps(res, ensure_ascii=False, indent=2))
        raise SystemExit(0 if res['found'] else 1)
    elif args.cmd == 'doi':
        print(json.dumps(doi(args.code), ensure_ascii=False, indent=2))
    else:
        print(json.dumps(list(inventory(args.root)), ensure_ascii=False, indent=2))


if __name__ == '__main__':
    main()

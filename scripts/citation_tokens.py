"""Numeric citations, inline rich-text helpers, semantic label resolution, and Quarto-style data bindings."""
from __future__ import annotations

import copy
import csv
import hashlib
from io import StringIO
import json
from pathlib import Path
import re
from typing import Any, Callable

NUMERIC = re.compile(r'\[\d+(?:[ \t]*[-–—,，][ \t]*\d+)*\]')
_MATH_INNER = r'(?:[^{}]|\{(?:[^{}]|\{(?:[^{}]|\{[^{}]*\})*\})*\})+'
RICH_TOKEN = re.compile(
    r'\{ref\}|\{(?:fn|fig|tab|eq|app_fig|app_tab|app_eq):\d+\}'
    r'|\{(?:sup|sub|it):[^{}]+\}|\{math:' + _MATH_INNER + r'\}'
)
LABEL_REF_RE = re.compile(r'\{(fig|tab|eq|sec):([A-Za-z][A-Za-z0-9_.\-]*)\}')
DATA_BIND_RE = re.compile(r'\{\{([A-Za-z][A-Za-z0-9_.\-]*)\}\}')


def plain_rich(text, ref=None, short=False, include_math=False, appendix_numbering='prefix'):
    """Expand inline rich-text tokens to the plain visible text rendered by Word.
    Note: python-docx Paragraph.text omits OMML <m:t> runs, so include_math=False matches p.text."""
    def _repl(m):
        tok = m.group(0)
        if tok == '{ref}':
            return ref if ref is not None else tok
        kind, val = tok[1:-1].split(':', 1)
        if kind == 'fn':
            return ''
        if kind == 'fig':
            return '图' + val
        if kind == 'tab':
            return '表' + val
        if kind == 'eq':
            return ('(公式' if short else '式(') + val + ')'
        if kind == 'app_fig':
            return ('图A-' if appendix_numbering == 'alpha' else '附图') + val
        if kind == 'app_tab':
            return ('表A-' if appendix_numbering == 'alpha' else '附表') + val
        if kind == 'app_eq':
            return ('式(A-' if appendix_numbering == 'alpha' else '附式(') + val + ')'
        if kind == 'math':
            return val if include_math else ''
        return val
    return RICH_TOKEN.sub(_repl, str(text))


def numbers(token, limit=10000):
    """Exclude zero-based intervals and repeated dimensions. Bound expansion before allocating."""
    result = []
    seen = set()
    for item in re.split('[,，]', token[1:-1]):
        ends = [int(x) for x in re.split('[-–—]', item)]
        if 0 in ends:
            return []
        if len(ends) > 2 or ends[0] > ends[-1]:
            raise ValueError('引文范围无效 ' + token)
        if len(ends) == 2 and ends[-1] - ends[0] + 1 > limit:
            raise ValueError('引文范围超出文献数量或安全上限 ' + token)
        for n in range(ends[0], ends[-1] + 1):
            if n in seen:
                return []
            seen.add(n)
            result.append(n)
    return result


def iter_text(block):
    """Only fields that are rendered as text, in Word order. Code and math are literal."""
    if isinstance(block, str):
        yield block
        return
    if 'lead' in block:
        yield block['lead']
    yield from block.get('list', [])
    for row in block.get('rows', []):
        yield from (str(value) for value in row)
    for key in ('note', 'analysis'):
        if block.get(key):
            yield block[key]


def _read_json_path(obj: Any, dotted: str) -> Any:
    cur = obj
    for part in dotted.split('.'):
        if isinstance(cur, dict) and part in cur:
            cur = cur[part]
        elif isinstance(cur, list) and part.isdigit() and int(part) < len(cur):
            cur = cur[int(part)]
        else:
            raise ValueError(f'数据绑定路径 "{dotted}" 在 JSON 中不存在')
    return cur


_SAFE_BINDING_FORMAT = re.compile(
    r'^(?P<prefix>[^{}\r\n]{0,32})\{:(?P<spec>(?:[<>=^])?(?:[ +-])?#?0?(?P<width>[1-9]\d{0,1})?,?(?:\.(?P<prec>\d{1,2}))?[bcdeEfFgGnosxX%]?)\}(?P<suffix>[^{}\r\n]{0,32})$'
)


def _safe_format_binding(fmt_str: Any, val: Any, key: str) -> str:
    """Safely format a data_binding scalar using a strict single-placeholder whitelist."""
    if not isinstance(fmt_str, str):
        raise ValueError(f'数据绑定 "{key}" 的 format 字段须为字符串')
    m = _SAFE_BINDING_FORMAT.fullmatch(fmt_str)
    if not m:
        raise ValueError(
            f'数据绑定 "{key}" 的 format 模式不合法或存在安全风险: {fmt_str!r} '
            '（仅允许单个匿名占位符如 "{:.2f}%"、"{:,d}"，禁止属性/下标访问与超宽填充）'
        )
    spec = m.group('spec')
    width = m.group('width')
    prec = m.group('prec')
    if (width and int(width) > 64) or (prec and int(prec) > 20):
        raise ValueError(f'数据绑定 "{key}" 的 format 宽度或精度超出安全上限: {fmt_str!r}')
    try:
        formatted = format(val, spec)
    except (ValueError, TypeError) as exc:
        raise ValueError(f'数据绑定 "{key}" 无法用格式 {fmt_str!r} 格式化值 {val!r}: {exc}') from exc
    return f"{m.group('prefix')}{formatted}{m.group('suffix')}"


def _load_data_bindings(d: dict[str, Any], base_dir: Path | None) -> tuple[dict[str, str], dict[str, list[list[str]]], dict[str, dict[str, Any]]]:
    """Load Quarto-style local JSON/CSV data_bindings with strict path & SHA-256 verification."""
    bindings = d.get('data_bindings')
    if not bindings:
        return {}, {}, {}
    if not isinstance(bindings, dict):
        raise ValueError('data_bindings 须为键值对象')
    folder = Path(base_dir).resolve() if base_dir is not None else None
    scalars: dict[str, str] = {}
    tables: dict[str, list[list[str]]] = {}
    verified: dict[str, dict[str, Any]] = {}

    for key, spec in bindings.items():
        if not isinstance(spec, dict) or not str(spec.get('file', '')).strip():
            raise ValueError(f'数据绑定 "{key}" 缺少 file 路径')
        if folder is None:
            raise ValueError(f'数据绑定 "{key}" 需要草稿基准目录以读取本地数据文件')
        rel = str(spec['file']).strip()
        target = (folder / rel).resolve()
        if not target.is_relative_to(folder):
            raise ValueError(f'数据绑定 "{key}" 文件必须位于草稿目录内: {rel}')
        if not target.is_file():
            raise ValueError(f'数据绑定 "{key}" 文件不存在: {rel}')
        raw = target.read_bytes()
        sha = hashlib.sha256(raw).hexdigest()
        if spec.get('sha256') and str(spec['sha256']).strip().lower() != sha:
            raise ValueError(f'数据绑定 "{key}" 文件哈希与记录不一致，请核对最新实验结果 ({rel})')

        ext = target.suffix.lower()
        if ext == '.csv':
            rows = list(csv.reader(StringIO(raw.decode('utf-8-sig'), newline='')))
            rows = [r for r in rows if any(c.strip() for c in r)]
            if not rows:
                raise ValueError(f'数据绑定 "{key}" CSV 文件为空: {rel}')
            if 'row' in spec or 'col' in spec:
                row, col = str(spec.get('row', '')), str(spec.get('col', ''))
                if not (row.isdecimal() and col.isdecimal()):
                    raise ValueError(f'数据绑定 "{key}" 的 row 和 col 须同时指定且为非负整数')
                try:
                    val = rows[int(row)][int(col)]
                except IndexError as exc:
                    raise ValueError(f'数据绑定 "{key}" CSV 下标越界 (row={row}, col={col}): {rel}') from exc
                fmt_str = spec.get('format')
                num_val = float(val) if re.fullmatch(r'[+-]?\d+(?:\.\d+)?', val.strip()) else val
                scalars[key] = _safe_format_binding(fmt_str, num_val, key) if fmt_str else val
            else:
                tables[key] = rows
        elif ext == '.json':
            payload = json.loads(raw.decode('utf-8-sig'))
            val = _read_json_path(payload, str(spec['path'])) if spec.get('path') else payload
            if isinstance(val, list) and val and all(isinstance(r, list) for r in val):
                tables[key] = [[str(c) for c in r] for r in val]
            else:
                fmt_str = spec.get('format')
                if fmt_str:
                    scalars[key] = _safe_format_binding(fmt_str, val, key)
                else:
                    scalars[key] = str(val)
        elif ext in ('.sqlite', '.db'):
            import sqlite3
            query = str(spec.get('query') or '').strip()
            if not re.match(r'^SELECT\b', query, re.I) or ';' in query.rstrip(';'):
                raise ValueError(f'数据绑定 "{key}" SQLite 仅允许单条只读 SELECT 查询: {rel}')
            uri = f'file:{target.as_posix()}?mode=ro'
            conn = sqlite3.connect(uri, uri=True)
            try:
                cur = conn.execute(query)
                cols = [d[0] for d in (cur.description or [])]
                fetched = cur.fetchall()
            finally:
                conn.close()
            if not fetched:
                raise ValueError(f'数据绑定 "{key}" SQLite 查询无结果: {rel}')
            if len(fetched) == 1 and len(fetched[0]) == 1 and not spec.get('as_table'):
                val = fetched[0][0]
                fmt_str = spec.get('format')
                scalars[key] = _safe_format_binding(fmt_str, val, key) if fmt_str else str(val)
            else:
                tables[key] = ([cols] if cols else []) + [[str(c) for c in row] for row in fetched]
        elif ext == '.xlsx':
            try:
                import openpyxl  # type: ignore
            except ImportError as exc:
                raise ValueError(f'数据绑定 "{key}" 读取 .xlsx 需要 openpyxl（运行 setup --install --with-excel）') from exc
            wb = openpyxl.load_workbook(target, read_only=True, data_only=True)
            try:
                sheet_name = spec.get('sheet') or wb.sheetnames[0]
                ws = wb[sheet_name]
                if spec.get('cell'):
                    val = ws[str(spec['cell'])].value
                    fmt_str = spec.get('format')
                    scalars[key] = _safe_format_binding(fmt_str, val, key) if fmt_str else str(val)
                else:
                    rows = [[str(c if c is not None else '') for c in row] for row in ws.iter_rows(values_only=True)]
                    rows = [r for r in rows if any(c.strip() for c in r)]
                    if not rows:
                        raise ValueError(f'数据绑定 "{key}" Excel 工作表为空: {rel}')
                    tables[key] = rows
            finally:
                wb.close()
        else:
            raise ValueError(f'数据绑定 "{key}" 仅支持 .json、.csv、.xlsx 或只读 .sqlite/.db 文件: {rel}')

        verified[key] = {'file': rel, 'sha256': sha, 'kind': 'table' if key in tables else 'scalar'}
    return scalars, tables, verified


def transform_draft_text(out: dict[str, Any], transform: Callable[[str], str]) -> None:
    """Rewrite prose in a private draft copy. Preserve code, equation blocks and source quotes."""
    def _walk_block(b: Any) -> Any:
        if isinstance(b, str):
            return transform(b)
        if not isinstance(b, dict):
            return b
        for field in ('figure', 'table', 'lead', 'note', 'analysis', 'caption'):
            if isinstance(b.get(field), str):
                b[field] = transform(b[field])
        if isinstance(b.get('list'), list):
            b['list'] = [transform(x) if isinstance(x, str) else x for x in b['list']]
        if isinstance(b.get('rows'), list):
            b['rows'] = [[transform(c) if isinstance(c, str) else c for c in row] for row in b['rows']]
        return b

    out['blocks'] = [_walk_block(b) for b in out.get('blocks', [])]
    if 'appendix' in out:
        out['appendix'] = [_walk_block(b) for b in out['appendix']]
    for k in ('abstract', 'abstract_en', 'thanks', 'footnotes'):
        if isinstance(out.get(k), str):
            out[k] = transform(out[k])
        elif isinstance(out.get(k), list):
            out[k] = [transform(x) if isinstance(x, str) else x for x in out[k]]
    for cl in out.get('claims', []):
        if isinstance(cl.get('text'), str):
            cl['text'] = transform(cl['text'])
    for src in out.get('sources', []):
        if isinstance(src.get('claim'), str):
            src['claim'] = transform(src['claim'])


def resolve_draft_ir(d: dict[str, Any], base_dir: Path | None = None, *, appendix_numbering: str | None = None) -> tuple[dict[str, Any], dict[str, Any]]:
    """Compile-time IR pass: resolve Quarto-style data_bindings and LaTeX-style semantic label cross-references.

    Returns ``(resolved_draft, metadata)`` without mutating ``d``.
    - Semantic labels: blocks with ``"label": "arch"`` on figure/table/equation/heading can be referenced
      anywhere via ``{fig:arch}``, ``{tab:perf}``, ``{eq:loss}``, ``{sec:method}``.
    - Data bindings: ``{{key}}`` in text and ``"from_binding": "key"`` on tables resolve from local
      JSON/CSV files with optional SHA-256 lock verification.
    """
    has_bindings = bool(d.get('data_bindings'))
    has_labels = any(
        isinstance(b, dict) and ('label' in b or 'from_binding' in b)
        for b in (d.get('blocks', []) + d.get('appendix', []))
    )
    # Fast check for label/binding tokens in text even if block lacked label (to catch unresolved references!)
    raw_blob = json.dumps(
        [d.get('blocks', []), d.get('appendix', []), d.get('abstract', ''), d.get('abstract_en', ''), d.get('thanks', ''), d.get('footnotes', []), d.get('claims', []), d.get('sources', [])],
        ensure_ascii=False,
    )
    has_tokens = bool(LABEL_REF_RE.search(raw_blob) or DATA_BIND_RE.search(raw_blob))
    if not (has_bindings or has_labels or has_tokens):
        return d, {'labels': {}, 'verified_bindings': {}}

    out = copy.deepcopy(d)
    scalars, tables, verified_bindings = _load_data_bindings(out, base_dir)

    if appendix_numbering is None:
        if out.get('profile') == 'teacher':
            import teacher
            try:
                appendix_numbering = teacher.resolve(out).get('appendix_numbering', 'continuous')
            except Exception:
                appendix_numbering = 'continuous'
        else:
            appendix_numbering = out.get('appendix_numbering', 'continuous')

    # Pass 1: collect all semantic labels and assign sequential numbers
    label_map: dict[tuple[str, str], str] = {}
    label_meta: dict[str, dict[str, Any]] = {}
    counts = {'fig': 0, 'tab': 0, 'eq': 0}
    app_counts = {'fig': 0, 'tab': 0, 'eq': 0}

    for is_app, scope_key in ((False, 'blocks'), (True, 'appendix')):
        for b in out.get(scope_key, []):
            if not isinstance(b, dict):
                continue
            if 'from_binding' in b and 'table' in b:
                bkey = str(b['from_binding'])
                if bkey not in tables:
                    raise ValueError(f'表格引用了未定义或非表格型数据绑定 from_binding="{bkey}"')
                b['rows'] = copy.deepcopy(tables[bkey])
                if 'widths' not in b:
                    b['widths'] = [2] * len(b['rows'][0])

            use_app = is_app and appendix_numbering != 'continuous'
            bucket = app_counts if use_app else counts
            kind = None
            if 'figure' in b:
                kind = 'fig'
            elif 'table' in b:
                kind = 'tab'
            elif 'equation' in b or 'math' in b or 'latex' in b:
                kind = 'eq'
            elif 'h' in b:
                kind = 'sec'

            if kind in ('fig', 'tab', 'eq'):
                bucket[kind] += 1
                num = bucket[kind]
                lbl = b.get('label')
                if lbl is not None:
                    lbl = str(lbl).strip()
                    if not re.fullmatch(r'[A-Za-z][A-Za-z0-9_.\-]*', lbl):
                        raise ValueError(f'无效的语义标签 label="{lbl}"（须以字母开头，仅含字母/数字/_.-）')
                    if (kind, lbl) in label_map:
                        raise ValueError(f'重复的语义标签 {kind}:{lbl}')
                    tok_kind = f'app_{kind}' if use_app else kind
                    label_map[(kind, lbl)] = f'{{{tok_kind}:{num}}}'
                    label_meta[f'{kind}:{lbl}'] = {'token': label_map[(kind, lbl)], 'number': num, 'appendix': use_app}
            elif kind == 'sec' and b.get('label') is not None:
                lbl = str(b['label']).strip()
                if not re.fullmatch(r'[A-Za-z][A-Za-z0-9_.\-]*', lbl):
                    raise ValueError(f'无效的章节语义标签 label="{lbl}"')
                if ('sec', lbl) in label_map:
                    raise ValueError(f'重复的章节语义标签 sec:{lbl}')
                heading_txt = str(b['h']).strip()
                m_sec = re.match(r'^((?:第?[0-9一二三四五六七八九十]+(?:[.．]\d+)*[章节]?)|(?:附录[A-Z]))', heading_txt)
                sec_ref = m_sec.group(1) if m_sec else heading_txt
                label_map[('sec', lbl)] = sec_ref
                label_meta[f'sec:{lbl}'] = {'token': sec_ref, 'heading': heading_txt}

    # Pass 2: rewrite {{binding}} and {fig/tab/eq/sec:label} across all text fields
    def _sub_text(s: str) -> str:
        def _bind_repl(m: re.Match) -> str:
            k = m.group(1)
            if k not in scalars:
                raise ValueError(f'正文引用了未定义的数据绑定 {{{{{k}}}}}')
            return scalars[k]

        def _lbl_repl(m: re.Match) -> str:
            k, lbl = m.group(1), m.group(2)
            if (k, lbl) not in label_map:
                raise ValueError(f'未定义的语义交叉引用 {{{k}:{lbl}}}，请核对目标块的 label 字段')
            return label_map[(k, lbl)]

        s = DATA_BIND_RE.sub(_bind_repl, s)
        s = LABEL_REF_RE.sub(_lbl_repl, s)
        return s

    transform_draft_text(out, _sub_text)
    return out, {'labels': label_meta, 'verified_bindings': verified_bindings}


def is_toc_style(style_name: str | None) -> bool:
    """Return ``True`` if a Word style name corresponds to a TOC paragraph style."""
    compact = re.sub(r'\s+', '', style_name or '').lower()
    return compact.startswith('toc') or compact.startswith('目录')

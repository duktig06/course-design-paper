"""Numeric citations and inline rich-text helpers shared by the generator and offline audits."""
import re

NUMERIC = re.compile(r'\[\d+(?:[ \t]*[-–—,，][ \t]*\d+)*\]')
_MATH_INNER = r'(?:[^{}]|\{(?:[^{}]|\{[^{}]*\})*\})+'
RICH_TOKEN = re.compile(
    r'\{ref\}|\{(?:fn|fig|tab|eq|app_fig|app_tab|app_eq):\d+\}|\{(?:sup|sub|it):[^{}]+\}|\{math:' + _MATH_INNER + r'\}'
)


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

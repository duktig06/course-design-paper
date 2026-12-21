"""Word-native numbering, structured & LaTeX OMML mathematics, and footnotes."""
from docx.oxml import OxmlElement as E
from docx.oxml.ns import qn
from docx.opc.part import XmlPart
from docx.opc.packuri import PackURI
from docx.opc.constants import RELATIONSHIP_TYPE as RT, CONTENT_TYPE as CT
from docx.shared import Pt
import re

GREEK_AND_SYMBOLS = {
    'alpha': 'α', 'beta': 'β', 'gamma': 'γ', 'delta': 'δ', 'epsilon': 'ϵ', 'varepsilon': 'ε',
    'zeta': 'ζ', 'eta': 'η', 'theta': 'θ', 'vartheta': 'ϑ', 'iota': 'ι', 'kappa': 'κ',
    'lambda': 'λ', 'mu': 'μ', 'nu': 'ν', 'xi': 'ξ', 'pi': 'π', 'varpi': 'ϖ',
    'rho': 'ρ', 'varrho': 'ϱ', 'sigma': 'σ', 'varsigma': 'ς', 'tau': 'τ', 'upsilon': 'υ',
    'phi': 'ϕ', 'varphi': 'φ', 'chi': 'χ', 'psi': 'ψ', 'omega': 'ω',
    'Gamma': 'Γ', 'Delta': 'Δ', 'Theta': 'Θ', 'Lambda': 'Λ', 'Xi': 'Ξ', 'Pi': 'Π',
    'Sigma': 'Σ', 'Upsilon': 'Υ', 'Phi': 'Φ', 'Psi': 'Ψ', 'Omega': 'Ω',
    'times': '×', 'cdot': '·', 'div': '÷', 'pm': '±', 'mp': '∓', 'ast': '∗', 'star': '⋆',
    'circ': '∘', 'bullet': '•', 'oplus': '⊕', 'otimes': '⊗', 'odot': '⊙',
    'leq': '≤', 'le': '≤', 'geq': '≥', 'ge': '≥', 'neq': '≠', 'ne': '≠', 'approx': '≈',
    'equiv': '≡', 'sim': '∼', 'simeq': '≃', 'cong': '≅', 'propto': '∝', 'll': '≪', 'gg': '≫',
    'in': '∈', 'notin': '∉', 'ni': '∋', 'subset': '⊂', 'subseteq': '⊆', 'supset': '⊃', 'supseteq': '⊇',
    'cup': '∪', 'cap': '∩', 'setminus': '∖', 'emptyset': '∅', 'varnothing': '∅',
    'forall': '∀', 'exists': '∃', 'neg': '¬', 'land': '∧', 'lor': '∨',
    'to': '→', 'rightarrow': '→', 'leftarrow': '←', 'leftrightarrow': '↔',
    'Rightarrow': '⇒', 'Leftarrow': '⇐', 'Leftrightarrow': '⇔', 'iff': '⇔', 'mapsto': '↦',
    'infty': '∞', 'partial': '∂', 'nabla': '∇', 'ell': 'ℓ', 'hbar': 'ℏ', 'Re': 'ℜ', 'Im': 'ℑ',
    'cdots': '⋯', 'ldots': '…', 'dots': '…', 'vdots': '⋮', 'ddots': '⋱',
    'perp': '⊥', 'parallel': '∥', 'angle': '∠', 'triangle': '△', 'degree': '°', 'prime': '′',
    'dagger': '†', 'ddagger': '‡', 'S': '§', 'P': '¶',
    '%': '%', '{': '{', '}': '}', '&': '&', '_': '_', '#': '#', '$': '$',
    ',': '\u2009', ';': '\u2004', ':': '\u2005', '!': '', ' ': ' ', 'quad': '  ', 'qquad': '    ',
}
NARY_OPS = {
    'sum': '∑', 'prod': '∏', 'coprod': '∐',
    'int': '∫', 'iint': '∬', 'iiint': '∭', 'oint': '∮',
    'bigcup': '⋃', 'bigcap': '⋂', 'bigoplus': '⨁', 'bigotimes': '⨂',
}
ACCENT_OPS = {
    'hat': '^', 'widehat': '^', 'bar': '¯', 'overline': '¯',
    'vec': '→', 'tilde': '~', 'widetilde': '~', 'dot': '˙', 'ddot': '¨',
}
FUNC_NAMES = {
    'sin', 'cos', 'tan', 'cot', 'sec', 'csc', 'arcsin', 'arccos', 'arctan',
    'sinh', 'cosh', 'tanh', 'log', 'ln', 'lg', 'exp', 'lim', 'limsup', 'liminf',
    'max', 'min', 'sup', 'inf', 'arg', 'argmin', 'argmax', 'det', 'dim', 'gcd',
    'hom', 'ker', 'Pr', 'mod', 'bmod', 'pmod', 'deg', 'rank', 'tr', 'diag', 'sign',
}
MATRIX_DELIMS = {
    'matrix': ('', ''), 'pmatrix': ('(', ')'), 'bmatrix': ('[', ']'),
    'Bmatrix': ('{', '}'), 'vmatrix': ('|', '|'), 'Vmatrix': ('‖', '‖'),
    'cases': ('{', ''),
}


def _is_italic_var(s):
    if len(s) != 1:
        return False
    code = ord(s)
    return (65 <= code <= 90) or (97 <= code <= 122) or (0x03B1 <= code <= 0x03C9)


SEQ_KINDS = ('Figure', 'Table', 'Equation', 'Source', 'AppendixFigure', 'AppendixTable', 'AppendixEquation')


def seq(p, kind, n, sz=12, cn='宋体', bold=False):
    from report import tag, field
    ident = 100000 * SEQ_KINDS.index(kind) + 100000 + n
    tag(p._p, 'bookmarkStart', id=ident, name='cdp' + kind + str(n))
    field(p, 'SEQ ' + kind + ' \\* ARABIC', str(n), sz, cn)
    p.runs[-2].bold = bold
    tag(p._p, 'bookmarkEnd', id=ident)


def link(p, kind, n, super_=False, sz=12, cn='宋体', bold=False):
    from report import field
    field(p, f'REF cdp{kind}{int(n)} \\h', str(n), sz, cn)
    p.runs[-2].bold = bold
    if super_:
        p.runs[-2].font.superscript = True


def math(parent, obj):
    """Tree with one operator per node, in Office Math order.
    Supports f, sSup, sSub, sSubSup, rad, nary, d, acc, m, sty."""
    if isinstance(obj, list):
        for x in obj:
            math(parent, x)
        return
    if isinstance(obj, str):
        run = E('m:r')
        parent.append(run)
        prop = E('m:rPr')
        run.append(prop)
        st = E('m:sty')
        st.set(qn('m:val'), 'i' if _is_italic_var(obj) else 'p')
        prop.append(st)
        t = E('m:t')
        t.text = obj
        run.append(t)
        return
    if not isinstance(obj, dict) or len(obj) != 1:
        raise ValueError('公式节点需为单键对象')
    op, values = next(iter(obj.items()))
    if op == 'sty':
        if not isinstance(values, list) or len(values) != 2 or values[0] not in ('p', 'i', 'b', 'bi') or not isinstance(values[1], str):
            raise ValueError('sty 需为 [样式(p/i/b/bi), 文本]')
        run = E('m:r')
        parent.append(run)
        prop = E('m:rPr')
        run.append(prop)
        st = E('m:sty')
        st.set(qn('m:val'), values[0])
        prop.append(st)
        t = E('m:t')
        t.text = values[1]
        run.append(t)
        return
    if op == 'nary':
        if not isinstance(values, list) or len(values) != 4 or not isinstance(values[0], str) or not values[0]:
            raise ValueError('nary 需为 [符号(如∑/∫), 下限, 上限, 主体]')
        el = E('m:nary')
        parent.append(el)
        pr = E('m:naryPr')
        el.append(pr)
        ch = E('m:chr')
        ch.set(qn('m:val'), values[0])
        pr.append(ch)
        loc = E('m:limLoc')
        loc.set(qn('m:val'), 'undOvr')
        pr.append(loc)
        if not values[1]:
            sh = E('m:subHide')
            sh.set(qn('m:val'), '1')
            pr.append(sh)
        if not values[2]:
            uh = E('m:supHide')
            uh.set(qn('m:val'), '1')
            pr.append(uh)
        for slot, x in zip(('sub', 'sup', 'e'), values[1:]):
            child = E('m:' + slot)
            el.append(child)
            if x:
                math(child, x)
        return
    if op == 'd':
        if not isinstance(values, list) or len(values) != 3 or not all(isinstance(v, str) for v in values[:2]):
            raise ValueError('d 需为 [左括号, 右括号, 内容]')
        el = E('m:d')
        parent.append(el)
        pr = E('m:dPr')
        el.append(pr)
        bc = E('m:begChr')
        bc.set(qn('m:val'), values[0])
        pr.append(bc)
        ec = E('m:endChr')
        ec.set(qn('m:val'), values[1])
        pr.append(ec)
        child = E('m:e')
        el.append(child)
        math(child, values[2])
        return
    if op == 'acc':
        if not isinstance(values, list) or len(values) != 2 or not isinstance(values[0], str) or not values[0]:
            raise ValueError('acc 需为 [顶标符号(如^/¯/→), 被修饰内容]')
        el = E('m:acc')
        parent.append(el)
        pr = E('m:accPr')
        el.append(pr)
        ch = E('m:chr')
        ch.set(qn('m:val'), values[0])
        pr.append(ch)
        child = E('m:e')
        el.append(child)
        math(child, values[1])
        return
    if op == 'm':
        if not isinstance(values, list) or not values or not all(isinstance(r, list) and len(r) == len(values[0]) and r for r in values):
            raise ValueError('m 矩阵需为非空等长二维数组')
        el = E('m:m')
        parent.append(el)
        for row in values:
            mr = E('m:mr')
            el.append(mr)
            for cell in row:
                ce = E('m:e')
                mr.append(ce)
                math(ce, cell)
        return
    slots = {'f': ['num', 'den'], 'sSup': ['e', 'sup'], 'sSub': ['e', 'sub'], 'sSubSup': ['e', 'sub', 'sup'], 'rad': ['deg', 'e']}.get(op)
    if not slots or not isinstance(values, list) or len(values) != len(slots):
        raise ValueError('公式参数错误 ' + op)
    el = E('m:' + op)
    parent.append(el)
    if op == 'rad' and not values[0]:
        pr = E('m:radPr')
        el.append(pr)
        hide = E('m:degHide')
        hide.set(qn('m:val'), '1')
        pr.append(hide)
    for slot, x in zip(slots, values):
        child = E('m:' + slot)
        el.append(child)
        math(child, x)


class _LatexParser:
    """Zero-dependency LaTeX-to-OMML AST compiler targeting native.math()."""
    TOKEN_RE = re.compile(
        r'\\(?:begin|end)\{[A-Za-z*]+\}'
        r'|\\[A-Za-z]+'
        r'|\\.'
        r'|[{}^_&]'
        r'|[0-9]+(?:\.[0-9]+)?'
        r'|\s+'
        r'|.'
    )

    def __init__(self, tex):
        cleaned = str(tex or '').strip()
        if cleaned.startswith('$$') and cleaned.endswith('$$'):
            cleaned = cleaned[2:-2].strip()
        elif cleaned.startswith('$') and cleaned.endswith('$'):
            cleaned = cleaned[1:-1].strip()
        elif cleaned.startswith('\\[') and cleaned.endswith('\\]'):
            cleaned = cleaned[2:-2].strip()
        self.tokens = [t for t in self.TOKEN_RE.findall(cleaned) if not t.isspace()]
        self.pos = 0

    def peek(self):
        return self.tokens[self.pos] if self.pos < len(self.tokens) else None

    def pop(self):
        tok = self.tokens[self.pos]
        self.pos += 1
        return tok

    def parse_seq(self, stop_tokens=()):
        items = []
        while self.pos < len(self.tokens):
            tok = self.peek()
            if tok in stop_tokens:
                break
            if tok == '\\right':
                break
            if tok.startswith('\\end{') and tok in stop_tokens:
                break
            items.append(self.parse_atom_with_scripts())
        return items

    def parse_group_or_atom(self):
        tok = self.peek()
        if tok is None:
            return ''
        if tok == '{':
            self.pop()
            nodes = self.parse_seq(stop_tokens=('}',))
            if self.peek() == '}':
                self.pop()
            return nodes[0] if len(nodes) == 1 else nodes
        return self.parse_primary()

    def parse_raw_text_group(self):
        if self.peek() != '{':
            return self.pop() if self.peek() is not None else ''
        self.pop()
        out = []
        depth = 1
        while self.pos < len(self.tokens) and depth > 0:
            t = self.pop()
            if t == '{':
                depth += 1
                out.append(t)
            elif t == '}':
                depth -= 1
                if depth > 0:
                    out.append(t)
            else:
                out.append(GREEK_AND_SYMBOLS.get(t[1:], t) if t.startswith('\\') else t)
        return ' '.join(out) if all(x.isascii() and x.isalnum() for x in out) and len(out) > 1 else ''.join(out)

    def parse_delim(self):
        tok = self.pop() if self.peek() is not None else ''
        if tok == '.':
            return ''
        if tok.startswith('\\'):
            name = tok[1:]
            return {'{': '{', '}': '}', 'langle': '⟨', 'rangle': '⟩', 'lfloor': '⌊', 'rfloor': '⌋',
                    'lceil': '⌈', 'rceil': '⌉', 'lvert': '|', 'rvert': '|', 'lVert': '‖', 'rVert': '‖',
                    '|': '‖'}.get(name, GREEK_AND_SYMBOLS.get(name, name))
        return tok

    def parse_atom_with_scripts(self):
        base = self.parse_primary()
        if isinstance(base, dict) and '_nary_sym' in base:
            sym = base['_nary_sym']
            sub = sup = ''
            while self.peek() in ('_', '^'):
                op = self.pop()
                arg = self.parse_group_or_atom()
                if op == '_':
                    sub = arg
                else:
                    sup = arg
            body = self.parse_atom_with_scripts() if self.peek() not in (None, '}', '\\\\', '&', '\\right') and not (self.peek() or '').startswith('\\end{') else ''
            return {'nary': [sym, sub, sup, body]}

        sub = sup = None
        while self.peek() in ('_', '^'):
            op = self.pop()
            arg = self.parse_group_or_atom()
            if op == '_':
                sub = arg
            else:
                sup = arg
        if sub is not None and sup is not None:
            return {'sSubSup': [base, sub, sup]}
        if sub is not None:
            return {'sSub': [base, sub]}
        if sup is not None:
            return {'sSup': [base, sup]}
        return base

    def parse_primary(self):
        tok = self.pop()
        if tok == '{':
            nodes = self.parse_seq(stop_tokens=('}',))
            if self.peek() == '}':
                self.pop()
            return nodes[0] if len(nodes) == 1 else nodes
        if tok == '\\frac' or tok == '\\dfrac' or tok == '\\tfrac':
            num = self.parse_group_or_atom()
            den = self.parse_group_or_atom()
            return {'f': [num, den]}
        if tok == '\\sqrt':
            deg = ''
            if self.peek() == '[':
                self.pop()
                deg_nodes = self.parse_seq(stop_tokens=(']',))
                if self.peek() == ']':
                    self.pop()
                deg = deg_nodes[0] if len(deg_nodes) == 1 else deg_nodes
            radicand = self.parse_group_or_atom()
            return {'rad': [deg, radicand]}
        if tok == '\\left':
            left_d = self.parse_delim()
            inner = self.parse_seq(stop_tokens=('\\right',))
            right_d = ''
            if self.peek() == '\\right':
                self.pop()
                right_d = self.parse_delim()
            return {'d': [left_d, right_d, inner]}
        if tok.startswith('\\begin{') and tok.endswith('}'):
            env = tok[7:-1]
            end_tok = f'\\end{{{env}}}'
            rows = []
            cur_row = []
            while self.pos < len(self.tokens) and self.peek() != end_tok:
                cell = self.parse_seq(stop_tokens=('&', '\\\\', end_tok))
                cur_row.append(cell if cell else [''])
                nxt = self.peek()
                if nxt == '&':
                    self.pop()
                elif nxt == '\\\\':
                    self.pop()
                    rows.append(cur_row)
                    cur_row = []
            if cur_row:
                rows.append(cur_row)
            if self.peek() == end_tok:
                self.pop()
            if not rows:
                return ''
            max_cols = max(len(r) for r in rows)
            for r in rows:
                while len(r) < max_cols:
                    r.append([''])
            mat = {'m': rows}
            ld, rd = MATRIX_DELIMS.get(env, ('', ''))
            return {'d': [ld, rd, [mat]]} if (ld or rd) else mat
        if tok.startswith('\\'):
            cmd = tok[1:]
            if cmd in NARY_OPS:
                return {'_nary_sym': NARY_OPS[cmd]}
            if cmd in ACCENT_OPS:
                arg = self.parse_group_or_atom()
                return {'acc': [ACCENT_OPS[cmd], arg]}
            if cmd in ('text', 'mathrm', 'operatorname', 'textrm', 'mbox'):
                return {'sty': ['p', self.parse_raw_text_group()]}
            if cmd in ('mathbf', 'textbf'):
                return {'sty': ['b', self.parse_raw_text_group()]}
            if cmd in ('boldsymbol', 'bm'):
                return {'sty': ['bi', self.parse_raw_text_group()]}
            if cmd in ('mathit', 'textit'):
                return {'sty': ['i', self.parse_raw_text_group()]}
            if cmd in FUNC_NAMES:
                return {'sty': ['p', cmd]}
            if cmd in GREEK_AND_SYMBOLS:
                return GREEK_AND_SYMBOLS[cmd]
            if cmd in ('displaystyle', 'textstyle', 'scriptstyle', 'limits', 'nolimits'):
                return ''
            return cmd
        return tok


def parse_latex(tex):
    """Compile a LaTeX math string into the native.math() AST."""
    if not isinstance(tex, str) or not tex.strip():
        raise ValueError('LaTeX 公式不能为空')
    ast = _LatexParser(tex).parse_seq()
    if not ast:
        raise ValueError('LaTeX 公式解析为空: ' + tex)
    return ast


def latex_to_omml(parent, tex):
    """Append native Word OMML elements for a LaTeX math expression onto parent <m:oMath>."""
    math(parent, parse_latex(tex))


def inline_math(p, tex):
    """Insert an inline native OMML <m:oMath> formula inside paragraph p."""
    om = E('m:oMath')
    p._p.append(om)
    latex_to_omml(om, tex)
    return om


def footnote(r, p, n):
    from report import tag, font
    values = r.d.get('footnotes', [])
    if not 1 <= n <= len(values) or not values[n - 1].strip():
        raise ValueError('脚注无效')
    if not hasattr(r, 'footpart'):
        root = E('w:footnotes')
        part = XmlPart(PackURI('/word/footnotes.xml'), CT.WML_FOOTNOTES, root, r.doc.part.package)
        r.doc.part.relate_to(part, RT.FOOTNOTES)
        r.footpart = root
        r.footids = []
        for i, key in [(-1, 'separator'), (0, 'continuationSeparator')]:
            note = tag(root, 'footnote', id=i, type=key)
            tag(tag(tag(note, 'p'), 'r'), key)
        settings = r.doc.settings.element
        pr = settings.find(qn('w:footnotePr'))
        if pr is None:
            pr = tag(settings, 'footnotePr')
        for node in list(pr):
            pr.remove(node)
        fn_fmt = 'decimalEnclosedCircle' if getattr(r, 'footnote_fmt', 'decimal') == 'circled' else 'decimal'
        fn_restart = getattr(r, 'footnote_restart', 'eachPage')
        tag(pr, 'numFmt', val=fn_fmt)
        tag(pr, 'numRestart', val=fn_restart)
        for i in (-1, 0):
            tag(pr, 'footnote', id=i)
    if n in r.footids:
        raise ValueError('每次脚注请使用独立编号')
    r.footids.append(n)
    mark = font(p.add_run(), size=9)
    mark.font.superscript = True
    tag(mark._r, 'footnoteReference', id=n)
    note = tag(r.footpart, 'footnote', id=n)
    para = tag(note, 'p')
    pr = tag(para, 'pPr')
    tag(pr, 'keepLines')
    tag(pr, 'spacing', line=240, lineRule='auto', after=0)
    for i in range(2):
        run = tag(para, 'r')
        prop = tag(run, 'rPr')
        tag(prop, 'rFonts', ascii='Times New Roman', eastAsia='宋体', hAnsi='Times New Roman')
        tag(prop, 'sz', val=18)
        if not i:
            tag(run, 'footnoteRef')
        else:
            t = tag(run, 't')
            t.text = ' ' + values[n - 1]
            t.set(qn('xml:space'), 'preserve')


def validate(doc, d, errors):
    names = doc._element.xpath('.//w:bookmarkStart/@w:name')
    if len(set(names)) != len(names):
        errors.append('书签名重复')
    starts = doc._element.xpath('.//w:bookmarkStart/@w:id')
    ends = doc._element.xpath('.//w:bookmarkEnd/@w:id')
    if sorted(starts) != sorted(ends) or len(starts) != len(set(starts)):
        errors.append('书签起止不配对')
    cmds = doc._element.xpath('.//w:instrText/text()')
    seqs = []
    links = []
    for cmd in cmds:
        m = re.match(r'\s*REF\s+(cdp\w+)', cmd)
        if m:
            links.append(m[1])
            if m[1] not in names:
                errors.append('交叉引用目标丢失 ' + m[1])
        m = re.match(r'\s*SEQ\s+(\w+)', cmd)
        if m:
            seqs.append(m[1])
    if not (seqs or links or doc.core_properties.identifier.startswith('course-design-paper:')):
        return
    for node in doc._element.xpath('.//w:instrText'):
        m = re.match(r'\s*REF\s+cdp(?:Appendix)?(?:Figure|Table|Equation|Source)(\d+)\b', node.text or '')
        if m:
            result = node.getparent().xpath('following-sibling::w:r[2]/w:t/text()')
            if result != [m[1]]:
                errors.append('交叉引用显示值与目标编号不符 ' + m[0].strip())
    import teacher as _teacher
    rules = _teacher.resolve(d) if d.get('profile') == 'teacher' else {}
    opts = rules if d.get('profile') == 'teacher' else d
    app_mode = opts.get('appendix_numbering', 'continuous')
    main_blocks = [b for b in d['blocks'] if isinstance(b, dict)]
    app_blocks = [b for b in d.get('appendix', []) if isinstance(b, dict)]
    author_year = d.get('citation_style') == 'author-year'
    if app_mode == 'continuous':
        all_blocks = main_blocks + app_blocks
        expected_counts = [
            ('Figure', sum('figure' in b for b in all_blocks)),
            ('Table', sum('table' in b for b in all_blocks)),
            ('Equation', sum('equation' in b or 'math' in b or 'latex' in b for b in all_blocks)),
        ]
    else:
        expected_counts = [
            ('Figure', sum('figure' in b for b in main_blocks)),
            ('Table', sum('table' in b for b in main_blocks)),
            ('Equation', sum('equation' in b or 'math' in b or 'latex' in b for b in main_blocks)),
            ('AppendixFigure', sum('figure' in b for b in app_blocks)),
            ('AppendixTable', sum('table' in b for b in app_blocks)),
            ('AppendixEquation', sum('equation' in b or 'math' in b or 'latex' in b for b in app_blocks)),
        ]
    if not author_year:
        expected_counts.append(('Source', len(d.get('references', []))))
    for k, count in expected_counts:
        if seqs.count(k) != count:
            errors.append('Word 自动编号数量不符 ' + k)
        for n in range(1, count + 1):
            key = 'cdp' + k + str(n)
            if key not in names or (k in ('Figure', 'Table', 'AppendixFigure', 'AppendixTable') and key not in links):
                errors.append('缺编号或正文引用 ' + key)
    if len(doc._element.xpath('.//w:footnoteReference')) != len(d.get('footnotes', [])):
        errors.append('脚注数量不符')

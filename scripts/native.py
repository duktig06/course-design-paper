"""Word-native numbering, strict LaTeX-to-OMML mathematics, source preservation, and footnotes."""
from __future__ import annotations

import argparse
import difflib
import json
import re
import zipfile
from pathlib import Path
from typing import Any

from docx.opc.constants import CONTENT_TYPE as CT, RELATIONSHIP_TYPE as RT
from docx.opc.packuri import PackURI
from docx.opc.part import XmlPart
from docx.oxml import OxmlElement as E
from docx.oxml.ns import qn
from lxml import etree

CUSTOM_XML_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml'
FORMULA_NS = 'urn:course-design-paper:formulas:v1'
FORMULA_PART_URI = '/customXml/cdp_formulas.xml'

GREEK_AND_SYMBOLS = {
    'alpha': 'α', 'beta': 'β', 'gamma': 'γ', 'delta': 'δ', 'epsilon': 'ϵ', 'varepsilon': 'ε',
    'zeta': 'ζ', 'eta': 'η', 'theta': 'θ', 'vartheta': 'ϑ', 'iota': 'ι', 'kappa': 'κ',
    'lambda': 'λ', 'mu': 'μ', 'nu': 'ν', 'xi': 'ξ', 'pi': 'π', 'varpi': 'ϖ',
    'rho': 'ρ', 'varrho': 'ϱ', 'sigma': 'σ', 'varsigma': 'ς', 'tau': 'τ', 'upsilon': 'υ',
    'phi': 'ϕ', 'varphi': 'φ', 'chi': 'χ', 'psi': 'ψ', 'omega': 'ω',
    'Gamma': 'Γ', 'Delta': 'Δ', 'Theta': 'Θ', 'Lambda': 'Λ', 'Xi': 'Ξ', 'Pi': 'Π',
    'Sigma': 'Σ', 'Upsilon': 'Υ', 'Phi': 'Φ', 'Psi': 'Ψ', 'Omega': 'Ω',
    'times': '×', 'cdot': '·', 'div': '÷', 'pm': '±', 'mp': '∓', 'ast': '∗', 'star': '⋆',
    'circ': '∘', 'bullet': '•', 'oplus': '⊕', 'otimes': '⊗', 'odot': '⊙', 'ominus': '⊖',
    'dagger': '†', 'ddagger': '‡', 'wedge': '∧', 'vee': '∨', 'amalg': '⨿', 'wr': '≀',
    'leq': '≤', 'le': '≤', 'geq': '≥', 'ge': '≥', 'neq': '≠', 'ne': '≠', 'approx': '≈',
    'equiv': '≡', 'sim': '∼', 'simeq': '≃', 'cong': '≅', 'propto': '∝', 'll': '≪', 'gg': '≫',
    'prec': '≺', 'succ': '≻', 'preceq': '⪯', 'succeq': '⪰', 'asymp': '≍', 'doteq': '≐',
    'triangleq': '≜', 'coloneqq': '≔', 'eqqcolon': '≕', 'mid': '∣', 'nmid': '∤', 'models': '⊨',
    'vdash': '⊢', 'dashv': '⊣', 'bowtie': '⋈',
    'in': '∈', 'notin': '∉', 'ni': '∋', 'subset': '⊂', 'subseteq': '⊆', 'supset': '⊃', 'supseteq': '⊇',
    'subsetneq': '⊊', 'supsetneq': '⊋', 'nsubseteq': '⊈', 'nsupseteq': '⊉',
    'cup': '∪', 'cap': '∩', 'setminus': '∖', 'emptyset': '∅', 'varnothing': '∅', 'sqcap': '⊓', 'sqcup': '⊔',
    'forall': '∀', 'exists': '∃', 'nexists': '∄', 'neg': '¬', 'lnot': '¬', 'land': '∧', 'lor': '∨',
    'top': '⊤', 'bot': '⊥', 'therefore': '∴', 'because': '∵',
    'to': '→', 'rightarrow': '→', 'leftarrow': '←', 'gets': '←', 'leftrightarrow': '↔',
    'longrightarrow': '⟶', 'longleftarrow': '⟵', 'longleftrightarrow': '⟷',
    'Rightarrow': '⇒', 'Leftarrow': '⇐', 'Leftrightarrow': '⇔', 'iff': '⇔', 'implies': '⇒',
    'impliedby': '⇐', 'mapsto': '↦', 'longmapsto': '⟼', 'uparrow': '↑', 'downarrow': '↓',
    'updownarrow': '↕', 'Uparrow': '⇑', 'Downarrow': '⇓', 'nearrow': '↗', 'searrow': '↘',
    'hookrightarrow': '↪', 'hookleftarrow': '↩', 'rightharpoonup': '⇀', 'rightharpoondown': '⇁',
    'infty': '∞', 'partial': '∂', 'nabla': '∇', 'ell': 'ℓ', 'hbar': 'ℏ', 'Re': 'ℜ', 'Im': 'ℑ',
    'aleph': 'ℵ', 'wp': '℘', 'imath': 'ı', 'jmath': 'ȷ', 'surd': '√',
    'cdots': '⋯', 'ldots': '…', 'dots': '…', 'vdots': '⋮', 'ddots': '⋱', 'dotsc': '…', 'dotsb': '⋯',
    'perp': '⊥', 'parallel': '∥', 'angle': '∠', 'measuredangle': '∡', 'triangle': '△',
    'triangledown': '▽', 'square': '□', 'Box': '□', 'Diamond': '◇', 'diamond': '⋄',
    'degree': '°', 'prime': '′', 'backprime': '‵', 'flat': '♭', 'natural': '♮', 'sharp': '♯',
    'S': '§', 'P': '¶', 'checkmark': '✓',
    'langle': '⟨', 'rangle': '⟩', 'lfloor': '⌊', 'rfloor': '⌋', 'lceil': '⌈', 'rceil': '⌉',
    'lvert': '|', 'rvert': '|', 'lVert': '‖', 'rVert': '‖', 'vert': '|', 'Vert': '‖', 'backslash': '\\',
    '%': '%', '{': '{', '}': '}', '&': '&', '_': '_', '#': '#', '$': '$', '|': '‖',
    ',': '\u2009', ';': '\u2004', ':': '\u2005', '!': '', ' ': ' ', 'quad': '  ', 'qquad': '    ',
    'enspace': ' ', 'thinspace': '\u2009', 'medspace': '\u2005', 'thickspace': '\u2004',
    'negthinspace': '', 'smallskip': ' ', 'medskip': ' ', 'bigskip': '  ',
    'textbackslash': '\\', 'textasciitilde': '~', 'textasciicircum': '^',
}

NOT_COMBINATIONS = {
    '=': '≠', '<': '≮', '>': '≯', '∈': '∉', '⊂': '⊄', '⊃': '⊅',
    '⊆': '⊈', '⊇': '⊉', '≡': '≢', '≈': '≉', '∼': '≁', '≃': '≄', '≅': '≇',
    '≤': '≰', '≥': '≱', '∣': '∤', '∥': '∦', '∃': '∄',
}

NARY_OPS = {
    'sum': '∑', 'prod': '∏', 'coprod': '∐',
    'int': '∫', 'iint': '∬', 'iiint': '∭', 'iiiint': '⨌', 'oint': '∮', 'oiint': '∯',
    'bigcup': '⋃', 'bigcap': '⋂', 'bigoplus': '⨁', 'bigotimes': '⨂', 'bigodot': '⨀',
    'bigvee': '⋁', 'bigwedge': '⋀', 'biguplus': '⨄', 'bigsqcup': '⨆',
}

ACCENT_OPS = {
    'hat': '^', 'widehat': '^', 'bar': '¯', 'overline': '¯', 'widebar': '¯',
    'vec': '→', 'overrightarrow': '→', 'overleftarrow': '←',
    'tilde': '~', 'widetilde': '~', 'dot': '˙', 'ddot': '¨', 'dddot': '⃛',
    'check': 'ˇ', 'breve': '˘', 'acute': '´', 'grave': '`',
}

FUNC_NAMES = {
    'sin', 'cos', 'tan', 'cot', 'sec', 'csc', 'arcsin', 'arccos', 'arctan',
    'sinh', 'cosh', 'tanh', 'coth', 'log', 'ln', 'lg', 'exp', 'lim', 'limsup', 'liminf',
    'max', 'min', 'sup', 'inf', 'arg', 'argmin', 'argmax', 'det', 'dim', 'gcd', 'lcm',
    'hom', 'ker', 'Pr', 'mod', 'bmod', 'pmod', 'deg', 'rank', 'tr', 'diag', 'sign', 'sgn',
    'var', 'Var', 'cov', 'Cov', 'corr', 'Corr', 'softmax', 'sigmoid', 'ReLU', 'relu',
    'span', 'supp', 'vol', 'dom', 'codom', 'img', 'im', 'coker', 'id', 'Id', 'proj', 'grad', 'divg', 'curl',
}

MATRIX_DELIMS = {
    'matrix': ('', ''), 'smallmatrix': ('', ''),
    'pmatrix': ('(', ')'), 'bmatrix': ('[', ']'),
    'Bmatrix': ('{', '}'), 'vmatrix': ('|', '|'), 'Vmatrix': ('‖', '‖'),
    'cases': ('{', ''), 'dcases': ('{', ''), 'rcases': ('', '}'),
}

ALIGNED_ENVS = {
    'align', 'align*', 'aligned', 'split', 'gather', 'gather*', 'gathered',
    'eqnarray', 'eqnarray*', 'multline', 'multline*', 'flalign', 'flalign*',
}

SUPPORTED_ENVS = set(MATRIX_DELIMS) | ALIGNED_ENVS | {'array', 'subarray'}

FONT_COMMANDS = {
    'text', 'mathrm', 'operatorname', 'textrm', 'mbox', 'textup', 'textnormal',
    'mathbf', 'textbf', 'bf', 'boldsymbol', 'bm', 'pmb',
    'mathit', 'textit', 'it', 'emph',
    'mathbb', 'mathcal', 'mathfrak', 'mathscr', 'mathsf', 'mathtt', 'textsf', 'texttt',
}

DELIM_SIZERS = {
    'big', 'Big', 'bigg', 'Bigg',
    'bigl', 'Bigl', 'biggl', 'Biggl',
    'bigr', 'Bigr', 'biggr', 'Biggr',
    'bigm', 'Bigm', 'biggm', 'Biggm',
}

STRUCTURAL_COMMANDS = {
    'frac', 'dfrac', 'tfrac', 'cfrac', 'binom', 'dbinom', 'tbinom', 'choose',
    'sqrt', 'left', 'right', 'middle', 'overset', 'underset', 'stackrel',
    'underline', 'overbrace', 'underbrace', 'not', 'cancel', 'boxed', 'phantom', 'hphantom', 'vphantom',
}

STYLE_DIRECTIVES = {
    'displaystyle', 'textstyle', 'scriptstyle', 'scriptscriptstyle',
    'limits', 'nolimits', 'notag', 'nonumber', 'allowdisplaybreaks',
}

KNOWN_COMMANDS = (
    set(GREEK_AND_SYMBOLS)
    | set(NARY_OPS)
    | set(ACCENT_OPS)
    | FUNC_NAMES
    | FONT_COMMANDS
    | DELIM_SIZERS
    | STRUCTURAL_COMMANDS
    | STYLE_DIRECTIVES
    | {'begin', 'end', 'tag', 'label', 'hspace', 'vspace', 'kern', 'mkern', 'color', 'textcolor'}
)

# Unicode Mathematical Alphanumeric Symbols for \mathbb, \mathcal, \mathfrak, \mathscr
_MATHBB_MAP = {
    'C': 'ℂ', 'H': 'ℍ', 'N': 'ℕ', 'P': 'ℙ', 'Q': 'ℚ', 'R': 'ℝ', 'Z': 'ℤ',
    **{chr(ord('A') + i): chr(0x1D538 + i) for i in range(26) if chr(ord('A') + i) not in 'CHNPQRZ'},
    **{chr(ord('a') + i): chr(0x1D552 + i) for i in range(26)},
    **{chr(ord('0') + i): chr(0x1D7D8 + i) for i in range(10)},
}

_MATHCAL_MAP = {
    'B': 'ℬ', 'E': 'ℰ', 'F': 'ℱ', 'H': 'ℋ', 'I': 'ℐ', 'L': 'ℒ', 'M': 'ℳ', 'R': 'ℛ',
    **{chr(ord('A') + i): chr(0x1D49C + i) for i in range(26) if chr(ord('A') + i) not in 'BEFHILMR'},
    'e': 'ℯ', 'g': 'ℊ', 'o': 'ℴ',
    **{chr(ord('a') + i): chr(0x1D4B6 + i) for i in range(26) if chr(ord('a') + i) not in 'ego'},
}

_MATHFRAK_MAP = {
    'C': 'ℭ', 'H': 'ℌ', 'I': 'ℑ', 'R': 'ℜ', 'Z': 'ℨ',
    **{chr(ord('A') + i): chr(0x1D504 + i) for i in range(26) if chr(ord('A') + i) not in 'CHIRZ'},
    **{chr(ord('a') + i): chr(0x1D51E + i) for i in range(26)},
}

_VALID_DELIMS = {
    '(', ')', '[', ']', '|', '/', '\\', '.', '{', '}',
    '\\{', '\\}', '\\|', '\\langle', '\\rangle', '\\lfloor', '\\rfloor',
    '\\lceil', '\\rceil', '\\lvert', '\\rvert', '\\lVert', '\\rVert',
    '\\vert', '\\Vert', '\\backslash', '\\uparrow', '\\downarrow', '\\updownarrow',
    '\\Uparrow', '\\Downarrow',
}


class FormulaError(ValueError):
    """Structured LaTeX formula syntax/compilation error with line number, context snippet, and fix suggestion."""

    def __init__(self, message: str, *, code: str = 'FORMULA_ERROR', tex: str = '',
                 position: int | None = None, fix_hint: str = ''):
        super().__init__(message)
        self.code = code
        self.tex = tex
        self.position = position
        self.fix_hint = fix_hint
        self.line: int | None = None
        self.snippet = ''
        if tex and position is not None:
            pos = max(0, min(int(position), len(tex)))
            self.line = tex.count('\n', 0, pos) + 1
            self.snippet = tex[max(0, pos - 18):min(len(tex), pos + 18)]

    def to_dict(self) -> dict[str, Any]:
        return {
            'code': self.code,
            'message': str(self),
            'tex': self.tex[:160],
            'position': self.position,
            'line': self.line,
            'snippet': self.snippet,
            'fix_hint': self.fix_hint,
        }


def _map_unicode_font(text: str, table: dict[str, str]) -> str:
    return ''.join(table.get(ch, ch) for ch in text)


def _is_italic_var(s: str) -> bool:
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


def _append_run(parent, text_val: str, *, sty: str | None = None, scr: str | None = None, aln: bool = False):
    run = E('m:r')
    parent.append(run)
    prop = E('m:rPr')
    run.append(prop)
    if aln:
        prop.append(E('m:aln'))
    if scr:
        sc = E('m:scr')
        sc.set(qn('m:val'), scr)
        prop.append(sc)
    st = E('m:sty')
    st.set(qn('m:val'), sty if sty is not None else ('i' if _is_italic_var(text_val) else 'p'))
    prop.append(st)
    t = E('m:t')
    t.text = text_val
    if text_val and (text_val[0].isspace() or text_val[-1].isspace()):
        t.set(qn('xml:space'), 'preserve')
    run.append(t)


def math(parent, obj):
    """Tree with one operator per node, in Office Math order.
    Supports f, fNoBar, sSup, sSub, sSubSup, rad, nary, d, acc, bar, limUpp, limLow, m, mLeft, eqArr, aln, sty, scr."""
    if isinstance(obj, list):
        for x in obj:
            math(parent, x)
        return
    if isinstance(obj, str):
        if not obj:
            return
        _append_run(parent, obj)
        return
    if not isinstance(obj, dict) or len(obj) != 1:
        raise FormulaError('公式节点需为单键对象', code='INVALID_AST')
    op, values = next(iter(obj.items()))
    if op == 'sty':
        if not isinstance(values, list) or len(values) != 2 or values[0] not in ('p', 'i', 'b', 'bi') or not isinstance(values[1], str):
            raise FormulaError('sty 需为 [样式(p/i/b/bi), 文本]', code='INVALID_AST')
        _append_run(parent, values[1], sty=values[0])
        return
    if op == 'scr':
        if not isinstance(values, list) or len(values) != 3 or values[0] not in ('roman', 'script', 'fraktur', 'double-struck', 'sans-serif', 'monospace'):
            raise FormulaError('scr 需为 [字体族, 样式, 文本]', code='INVALID_AST')
        _append_run(parent, str(values[2]), sty=values[1], scr=values[0])
        return
    if op == 'aln':
        if isinstance(values, str) and values:
            _append_run(parent, values, aln=True)
        else:
            _append_run(parent, '', sty='p', aln=True)
            if values:
                math(parent, values)
        return
    if op == 'eqArr':
        if not isinstance(values, list) or not values:
            raise FormulaError('eqArr 需为非空行数组', code='INVALID_AST')
        el = E('m:eqArr')
        parent.append(el)
        pr = E('m:eqArrPr')
        el.append(pr)
        bjc = E('m:baseJc')
        bjc.set(qn('m:val'), 'center')
        pr.append(bjc)
        for row in values:
            ce = E('m:e')
            el.append(ce)
            math(ce, row)
        return
    if op == 'fNoBar':
        if not isinstance(values, list) or len(values) != 2:
            raise FormulaError('fNoBar 需为 [上, 下]', code='INVALID_AST')
        el = E('m:f')
        parent.append(el)
        pr = E('m:fPr')
        el.append(pr)
        tp = E('m:type')
        tp.set(qn('m:val'), 'noBar')
        pr.append(tp)
        for slot, x in zip(('num', 'den'), values):
            child = E('m:' + slot)
            el.append(child)
            math(child, x)
        return
    if op == 'bar':
        if not isinstance(values, list) or len(values) != 2 or values[0] not in ('top', 'bot'):
            raise FormulaError('bar 需为 [top/bot, 内容]', code='INVALID_AST')
        el = E('m:bar')
        parent.append(el)
        pr = E('m:barPr')
        el.append(pr)
        pos = E('m:pos')
        pos.set(qn('m:val'), values[0])
        pr.append(pos)
        ce = E('m:e')
        el.append(ce)
        math(ce, values[1])
        return
    if op in ('limUpp', 'limLow'):
        if not isinstance(values, list) or len(values) != 2:
            raise FormulaError(f'{op} 需为 [主体, 标注]', code='INVALID_AST')
        el = E('m:' + op)
        parent.append(el)
        ce = E('m:e')
        el.append(ce)
        math(ce, values[0])
        lim = E('m:lim')
        el.append(lim)
        math(lim, values[1])
        return
    if op == 'nary':
        if not isinstance(values, list) or len(values) not in (4, 5) or not isinstance(values[0], str) or not values[0]:
            raise FormulaError('nary 需为 [符号(如∑/∫), 下限, 上限, 主体(, limLoc)]', code='INVALID_AST')
        lim_loc = values[4] if len(values) == 5 and values[4] in ('undOvr', 'subSup') else 'undOvr'
        el = E('m:nary')
        parent.append(el)
        pr = E('m:naryPr')
        el.append(pr)
        ch = E('m:chr')
        ch.set(qn('m:val'), values[0])
        pr.append(ch)
        loc = E('m:limLoc')
        loc.set(qn('m:val'), lim_loc)
        pr.append(loc)
        if not values[1]:
            sh = E('m:subHide')
            sh.set(qn('m:val'), '1')
            pr.append(sh)
        if not values[2]:
            uh = E('m:supHide')
            uh.set(qn('m:val'), '1')
            pr.append(uh)
        for slot, x in zip(('sub', 'sup', 'e'), values[1:4]):
            child = E('m:' + slot)
            el.append(child)
            if x:
                math(child, x)
        return
    if op == 'd':
        if not isinstance(values, list) or len(values) != 3 or not all(isinstance(v, str) for v in values[:2]):
            raise FormulaError('d 需为 [左括号, 右括号, 内容]', code='INVALID_AST')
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
            raise FormulaError('acc 需为 [顶标符号(如^/¯/→), 被修饰内容]', code='INVALID_AST')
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
    if op in ('m', 'mLeft'):
        if not isinstance(values, list) or not values or not all(isinstance(r, list) and len(r) == len(values[0]) and r for r in values):
            raise FormulaError('m 矩阵需为非空等长二维数组', code='INVALID_AST')
        el = E('m:m')
        parent.append(el)
        if op == 'mLeft':
            mpr = E('m:mPr')
            el.append(mpr)
            mcs = E('m:mcs')
            mpr.append(mcs)
            mc = E('m:mc')
            mcs.append(mc)
            mcpr = E('m:mcPr')
            mc.append(mcpr)
            cnt = E('m:count')
            cnt.set(qn('m:val'), str(len(values[0])))
            mcpr.append(cnt)
            jc = E('m:mcJc')
            jc.set(qn('m:val'), 'left')
            mcpr.append(jc)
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
        raise FormulaError('公式参数错误 ' + op, code='INVALID_AST')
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
    """Strict zero-dependency LaTeX-to-OMML AST compiler targeting native.math()."""
    TOKEN_RE = re.compile(
        r'\\(?:begin|end)\{[A-Za-z*]+\}'
        r'|\\[A-Za-z]+'
        r'|\\.'
        r'|[{}^_&]'
        r'|[0-9]+(?:\.[0-9]+)?'
        r'|\s+'
        r'|.'
    )

    def __init__(self, tex: str, strict: bool = True):
        self.raw_tex = str(tex or '')
        self.strict = strict
        cleaned = self.raw_tex.strip()
        if cleaned.startswith('$$') and cleaned.endswith('$$') and len(cleaned) >= 4:
            cleaned = cleaned[2:-2].strip()
        elif cleaned.startswith('$') and cleaned.endswith('$') and len(cleaned) >= 2:
            cleaned = cleaned[1:-1].strip()
        elif cleaned.startswith('\\[') and cleaned.endswith('\\]') and len(cleaned) >= 4:
            cleaned = cleaned[2:-2].strip()
        self.cleaned = cleaned
        self.tokens: list[str] = []
        self.offsets: list[int] = []
        for m in self.TOKEN_RE.finditer(cleaned):
            tok = m.group(0)
            if not tok.isspace():
                self.tokens.append(tok)
                self.offsets.append(m.start())
        self.pos = 0
        if self.strict:
            self._prevalidate()

    def _err(self, message: str, code: str, idx: int | None = None, fix_hint: str = '') -> FormulaError:
        offset = self.offsets[idx] if idx is not None and 0 <= idx < len(self.offsets) else None
        return FormulaError(message, code=code, tex=self.cleaned, position=offset, fix_hint=fix_hint)

    def _prevalidate(self) -> None:
        """Strictly validate braces, environments, \\left/\\right pairs, brackets, and unknown commands."""
        brace_stack: list[int] = []
        env_stack: list[tuple[str, int]] = []
        lr_stack: list[int] = []
        # Track plain () and [] pairs outside \left/\right/\text-like groups
        bracket_stack: list[tuple[str, int, bool]] = []  # (char, token_idx, saw_comma)

        i = 0
        n = len(self.tokens)
        while i < n:
            tok = self.tokens[i]

            # Skip raw text content inside \text{...} / \textrm{...} / \mbox{...} / \label{...} / \tag{...}
            if tok in ('\\text', '\\textrm', '\\mbox', '\\textup', '\\textnormal', '\\textbf', '\\textit', '\\label', '\\tag', '\\hspace', '\\vspace', '\\color', '\\textcolor'):
                if i + 1 < n and self.tokens[i + 1] == '{':
                    j = i + 2
                    depth = 1
                    while j < n and depth > 0:
                        if self.tokens[j] == '{':
                            depth += 1
                        elif self.tokens[j] == '}':
                            depth -= 1
                        j += 1
                    if depth != 0:
                        raise self._err(f'命令 {tok} 的花括号未闭合', 'UNMATCHED_BRACE', i + 1, '补全闭合花括号 "}"')
                    i = j
                    continue

            if tok == '{':
                brace_stack.append(i)
            elif tok == '}':
                if not brace_stack:
                    raise self._err('多余的闭合花括号 "}"', 'UNMATCHED_BRACE', i, '删除多余 "}" 或补齐对应的 "{"')
                brace_stack.pop()
            elif tok.startswith('\\begin{') and tok.endswith('}'):
                env = tok[7:-1]
                if env not in SUPPORTED_ENVS:
                    close = difflib.get_close_matches(env, sorted(SUPPORTED_ENVS), n=3)
                    hint = f'可改用: {", ".join(close)}' if close else '支持矩阵(pmatrix/bmatrix)、分段(cases/dcases)、多行对齐(aligned/align/gather/split)'
                    raise self._err(f'不支持或未知的公式环境 \\begin{{{env}}}', 'UNKNOWN_ENV', i, hint)
                env_stack.append((env, i))
            elif tok.startswith('\\end{') and tok.endswith('}'):
                env = tok[5:-1]
                if not env_stack:
                    raise self._err(f'多余的 \\end{{{env}}}，缺少对应的 \\begin{{{env}}}', 'UNMATCHED_ENV', i, f'补齐 \\begin{{{env}}} 或删除多余 \\end{{{env}}}')
                open_env, open_idx = env_stack.pop()
                if open_env != env:
                    raise self._err(f'环境不匹配：\\begin{{{open_env}}} 与 \\end{{{env}}}', 'UNMATCHED_ENV', i, f'将 \\end{{{env}}} 改为 \\end{{{open_env}}}')
            elif tok == '\\left':
                if i + 1 >= n or self.tokens[i + 1] not in _VALID_DELIMS:
                    nxt = self.tokens[i + 1] if i + 1 < n else 'EOF'
                    raise self._err(f'\\left 后缺少合法定界符（实际为 {nxt}）', 'INVALID_DELIMITER', i, '在 \\left 后紧跟 (、[、\\{、|、\\langle 或 .')
                lr_stack.append(i)
                i += 2
                continue
            elif tok == '\\right':
                if not lr_stack:
                    raise self._err('多余的 \\right，缺少对应的 \\left', 'UNMATCHED_LEFT_RIGHT', i, '补齐对应的 \\left 或删除多余 \\right')
                if i + 1 >= n or self.tokens[i + 1] not in _VALID_DELIMS:
                    nxt = self.tokens[i + 1] if i + 1 < n else 'EOF'
                    raise self._err(f'\\right 后缺少合法定界符（实际为 {nxt}）', 'INVALID_DELIMITER', i, '在 \\right 后紧跟 )、]、\\}、|、\\rangle 或 .')
                lr_stack.pop()
                i += 2
                continue
            elif tok in ('(', '['):
                prev = self.tokens[i - 1] if i > 0 else ''
                if prev not in ('\\left', '\\right', '\\middle') and not (prev.startswith('\\') and prev[1:] in DELIM_SIZERS):
                    bracket_stack.append((tok, i, False))
            elif tok == ',':
                if bracket_stack:
                    ch, idx0, _ = bracket_stack[-1]
                    bracket_stack[-1] = (ch, idx0, True)
            elif tok in (')', ']'):
                prev = self.tokens[i - 1] if i > 0 else ''
                if prev not in ('\\left', '\\right', '\\middle') and not (prev.startswith('\\') and prev[1:] in DELIM_SIZERS):
                    if not bracket_stack:
                        raise self._err(f'多余的右括号 "{tok}"，缺少匹配的左括号', 'UNMATCHED_BRACKET', i, f'检查并补齐对应的左括号或删除多余 "{tok}"')
                    open_ch, open_idx, saw_comma = bracket_stack.pop()
                    expected = ')' if open_ch == '(' else ']'
                    # Allow standard mathematical half-open intervals [a, b) or (a, b]
                    if tok != expected and not saw_comma:
                        raise self._err(f'括号不匹配："{open_ch}" 与 "{tok}"', 'UNMATCHED_BRACKET', i, f'将 "{tok}" 改为 "{expected}"，或若为半开区间请使用逗号分隔')
            elif tok.startswith('\\') and tok != '\\\\':
                cmd = tok[1:]
                if cmd and cmd not in KNOWN_COMMANDS:
                    close = difflib.get_close_matches(cmd, sorted(KNOWN_COMMANDS), n=3)
                    cands = ', '.join('\\' + c for c in close)
                    hint = f'是否想输入: {cands}？' if close else '请检查命令拼写，或用 \\operatorname{...}/\\text{...} 表示自定义算子'
                    raise self._err(f'未知 LaTeX 命令 \\{cmd}', 'UNKNOWN_COMMAND', i, hint)
                if cmd in DELIM_SIZERS:
                    # Skip the delimiter token right after \big/\Big etc.
                    if i + 1 < n and self.tokens[i + 1] in _VALID_DELIMS:
                        i += 2
                        continue
            i += 1

        if brace_stack:
            raise self._err('存在未闭合的花括号 "{"', 'UNMATCHED_BRACE', brace_stack[-1], '在公式末尾或对应位置补全 "}"')
        if lr_stack:
            raise self._err('存在未闭合的 \\left（缺少 \\right）', 'UNMATCHED_LEFT_RIGHT', lr_stack[-1], '在对应位置补全 \\right. 或右定界符')
        if env_stack:
            env, eidx = env_stack[-1]
            raise self._err(f'环境 \\begin{{{env}}} 未闭合', 'UNMATCHED_ENV', eidx, f'补全 \\end{{{env}}}')
        if bracket_stack:
            ch, bidx, _ = bracket_stack[-1]
            expected = ')' if ch == '(' else ']'
            raise self._err(f'存在未闭合的括号 "{ch}"', 'UNMATCHED_BRACKET', bidx, f'补全对应的 "{expected}"')

    def peek(self) -> str | None:
        return self.tokens[self.pos] if self.pos < len(self.tokens) else None

    def pop(self) -> str:
        tok = self.tokens[self.pos]
        self.pos += 1
        return tok

    def parse_top_level(self):
        """Parse full expression; top-level '\\\\' splits into an OMML eqArr automatically."""
        rows = []
        while self.pos < len(self.tokens):
            row = self._parse_aligned_row(stop_tokens=('\\\\',))
            rows.append(row)
            if self.peek() == '\\\\':
                self.pop()
                # Skip optional vertical spacing like \\[4pt]
                if self.peek() == '[':
                    self._skip_bracket_opt()
        if len(rows) == 1:
            return rows[0]
        return [{'eqArr': rows}]

    def _skip_bracket_opt(self):
        if self.peek() != '[':
            return
        self.pop()
        while self.pos < len(self.tokens) and self.peek() != ']':
            self.pop()
        if self.peek() == ']':
            self.pop()

    def _parse_aligned_row(self, stop_tokens=()):
        """Parse a sequence inside an aligned row, converting '&' into OMML alignment markers."""
        items = []
        while self.pos < len(self.tokens):
            tok = self.peek()
            if tok in stop_tokens:
                break
            if tok == '\\right':
                break
            if tok and tok.startswith('\\end{') and tok in stop_tokens:
                break
            if tok == '&':
                self.pop()
                nxt = self.peek()
                if nxt is not None and nxt not in stop_tokens and nxt != '&' and nxt != '\\right':
                    target = self.parse_atom_with_scripts()
                    items.append({'aln': target})
                else:
                    items.append({'aln': ''})
                continue
            items.append(self.parse_atom_with_scripts())
        return items

    def parse_seq(self, stop_tokens=()):
        items = []
        while self.pos < len(self.tokens):
            tok = self.peek()
            if tok in stop_tokens:
                break
            if tok == '\\right':
                break
            if tok and tok.startswith('\\end{') and tok in stop_tokens:
                break
            items.append(self.parse_atom_with_scripts())
        return items

    def parse_group_or_atom(self, required_for: str = ''):
        tok = self.peek()
        if tok is None or tok in ('}', '&', '\\\\', '\\right') or tok.startswith('\\end{'):
            if self.strict and required_for:
                raise self._err(f'命令 {required_for} 缺少必需参数', 'MISSING_ARG', max(0, self.pos - 1), f'为 {required_for} 补充 {{...}} 参数')
            return ''
        if tok == '{':
            self.pop()
            nodes = self.parse_seq(stop_tokens=('}',))
            if self.peek() == '}':
                self.pop()
            return nodes[0] if len(nodes) == 1 else nodes
        return self.parse_primary()

    def parse_raw_text_group(self, required_for: str = ''):
        tok = self.peek()
        if tok is None or tok in ('}', '&', '\\\\', '\\right') or tok.startswith('\\end{'):
            if self.strict and required_for:
                raise self._err(f'命令 {required_for} 缺少参数', 'MISSING_ARG', max(0, self.pos - 1), f'为 {required_for} 补充 {{...}} 内容')
            return ''
        if tok != '{':
            t = self.pop()
            if t.startswith('\\'):
                return GREEK_AND_SYMBOLS.get(t[1:], t[1:])
            return t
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
            return {
                '{': '{', '}': '}', 'langle': '⟨', 'rangle': '⟩', 'lfloor': '⌊', 'rfloor': '⌋',
                'lceil': '⌈', 'rceil': '⌉', 'lvert': '|', 'rvert': '|', 'lVert': '‖', 'rVert': '‖',
                'vert': '|', 'Vert': '‖', '|': '‖', 'backslash': '\\',
            }.get(name, GREEK_AND_SYMBOLS.get(name, name))
        return tok

    def parse_atom_with_scripts(self):
        if self.peek() in ('_', '^'):
            if self.strict:
                op = self.peek()
                raise self._err(f'上下标 "{op}" 缺少基底元素', 'MISSING_BASE', self.pos, f'在 "{op}" 前补充基底变量或空组 {{}}')
            base = ''
        else:
            base = self.parse_primary()

        if isinstance(base, dict) and '_nary_sym' in base:
            sym = base['_nary_sym']
            lim_loc = 'subSup' if sym in ('∫', '∬', '∭', '∮') else 'undOvr'
            while self.peek() in ('\\limits', '\\nolimits'):
                lim_cmd = self.pop()
                lim_loc = 'undOvr' if lim_cmd == '\\limits' else 'subSup'
            sub = sup = ''
            seen_sub = seen_sup = False
            while self.peek() in ('_', '^'):
                op = self.pop()
                if self.strict and ((op == '_' and seen_sub) or (op == '^' and seen_sup)):
                    raise self._err(f'重复的{"下标" if op == "_" else "上标"}', 'DOUBLE_SCRIPT', self.pos - 1, '使用花括号明确嵌套，如 x^{a^b}')
                arg = self.parse_group_or_atom(required_for=op)
                if op == '_':
                    sub, seen_sub = arg, True
                else:
                    sup, seen_sup = arg, True
            nxt = self.peek()
            body = (
                self.parse_atom_with_scripts()
                if nxt not in (None, '}', '\\\\', '&', '\\right') and not (nxt or '').startswith('\\end{')
                else ''
            )
            return {'nary': [sym, sub, sup, body, lim_loc]}

        sub = sup = None
        while self.peek() in ('_', '^'):
            op = self.pop()
            if self.strict and ((op == '_' and sub is not None) or (op == '^' and sup is not None)):
                raise self._err(f'重复的{"下标" if op == "_" else "上标"}', 'DOUBLE_SCRIPT', self.pos - 1, '请用花括号分组，如 {x_i}_j 或 x^{a^b}')
            arg = self.parse_group_or_atom(required_for=op)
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
        if tok in ('\\frac', '\\dfrac', '\\tfrac', '\\cfrac'):
            num = self.parse_group_or_atom(required_for=tok)
            den = self.parse_group_or_atom(required_for=tok)
            return {'f': [num, den]}
        if tok in ('\\binom', '\\dbinom', '\\tbinom'):
            top = self.parse_group_or_atom(required_for=tok)
            bot = self.parse_group_or_atom(required_for=tok)
            return {'d': ['(', ')', [{'fNoBar': [top, bot]}]]}
        if tok == '\\sqrt':
            deg = ''
            if self.peek() == '[':
                self.pop()
                deg_nodes = self.parse_seq(stop_tokens=(']',))
                if self.peek() == ']':
                    self.pop()
                deg = deg_nodes[0] if len(deg_nodes) == 1 else deg_nodes
            radicand = self.parse_group_or_atom(required_for='\\sqrt')
            return {'rad': [deg, radicand]}
        if tok in ('\\overset', '\\stackrel'):
            top = self.parse_group_or_atom(required_for=tok)
            base = self.parse_group_or_atom(required_for=tok)
            return {'limUpp': [base, top]}
        if tok == '\\underset':
            bot = self.parse_group_or_atom(required_for=tok)
            base = self.parse_group_or_atom(required_for=tok)
            return {'limLow': [base, bot]}
        if tok == '\\underline':
            inner = self.parse_group_or_atom(required_for=tok)
            return {'bar': ['bot', inner]}
        if tok in ('\\overbrace', '\\underbrace'):
            inner = self.parse_group_or_atom(required_for=tok)
            return {'bar': ['top' if tok == '\\overbrace' else 'bot', inner]}
        if tok == '\\not':
            nxt = self.parse_group_or_atom(required_for='\\not')
            if isinstance(nxt, str) and nxt in NOT_COMBINATIONS:
                return NOT_COMBINATIONS[nxt]
            return ['¬', nxt]
        if tok in ('\\cancel', '\\boxed', '\\phantom', '\\hphantom', '\\vphantom'):
            return self.parse_group_or_atom(required_for=tok)
        if tok == '\\left':
            left_d = self.parse_delim()
            inner = self.parse_seq(stop_tokens=('\\right',))
            right_d = ''
            if self.peek() == '\\right':
                self.pop()
                right_d = self.parse_delim()
            return {'d': [left_d, right_d, inner]}
        if tok == '\\middle':
            return self.parse_delim()
        if tok.startswith('\\begin{') and tok.endswith('}'):
            env = tok[7:-1]
            end_tok = f'\\end{{{env}}}'
            # Skip optional column spec like \begin{array}{cc}
            if env == 'array' and self.peek() == '{':
                self.parse_raw_text_group()
            if env in ALIGNED_ENVS:
                rows = []
                while self.pos < len(self.tokens) and self.peek() != end_tok:
                    row = self._parse_aligned_row(stop_tokens=('\\\\', end_tok))
                    if row:
                        rows.append(row)
                    if self.peek() == '\\\\':
                        self.pop()
                        if self.peek() == '[':
                            self._skip_bracket_opt()
                if self.peek() == end_tok:
                    self.pop()
                if not rows:
                    return ''
                return {'eqArr': rows}

            # Matrix or piecewise cases environment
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
                    if self.peek() == '[':
                        self._skip_bracket_opt()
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
            is_cases = env in ('cases', 'dcases', 'rcases')
            mat = {'mLeft' if is_cases else 'm': rows}
            ld, rd = MATRIX_DELIMS.get(env, ('', ''))
            return {'d': [ld, rd, [mat]]} if (ld or rd) else mat

        if tok.startswith('\\'):
            cmd = tok[1:]
            if cmd in NARY_OPS:
                return {'_nary_sym': NARY_OPS[cmd]}
            if cmd in ACCENT_OPS:
                arg = self.parse_group_or_atom(required_for=tok)
                if cmd == 'overline':
                    return {'bar': ['top', arg]}
                return {'acc': [ACCENT_OPS[cmd], arg]}
            if cmd == 'mathbb':
                raw = self.parse_raw_text_group(required_for=tok)
                return {'sty': ['p', _map_unicode_font(raw, _MATHBB_MAP)]}
            if cmd == 'mathcal':
                raw = self.parse_raw_text_group(required_for=tok)
                return {'sty': ['p', _map_unicode_font(raw, _MATHCAL_MAP)]}
            if cmd == 'mathfrak':
                raw = self.parse_raw_text_group(required_for=tok)
                return {'sty': ['p', _map_unicode_font(raw, _MATHFRAK_MAP)]}
            if cmd == 'mathscr':
                raw = self.parse_raw_text_group(required_for=tok)
                return {'scr': ['script', 'p', raw]}
            if cmd in ('mathsf', 'textsf'):
                raw = self.parse_raw_text_group(required_for=tok)
                return {'scr': ['sans-serif', 'p', raw]}
            if cmd in ('mathtt', 'texttt'):
                raw = self.parse_raw_text_group(required_for=tok)
                return {'scr': ['monospace', 'p', raw]}
            def _resolve_style_text(raw_inner: str) -> str:
                return re.sub(
                    r'\\([A-Za-z]+)',
                    lambda m: GREEK_AND_SYMBOLS.get(m.group(1), m.group(0)),
                    raw_inner,
                )

            if cmd in ('text', 'mathrm', 'operatorname', 'textrm', 'mbox', 'textup', 'textnormal'):
                return {'sty': ['p', _resolve_style_text(self.parse_raw_text_group(required_for=tok))]}
            if cmd in ('mathbf', 'textbf', 'bf'):
                return {'sty': ['b', _resolve_style_text(self.parse_raw_text_group(required_for=tok))]}
            if cmd in ('boldsymbol', 'bm', 'pmb'):
                return {'sty': ['bi', _resolve_style_text(self.parse_raw_text_group(required_for=tok))]}
            if cmd in ('mathit', 'textit', 'it', 'emph'):
                return {'sty': ['i', _resolve_style_text(self.parse_raw_text_group(required_for=tok))]}
            if cmd in DELIM_SIZERS:
                return self.parse_delim() if self.peek() in _VALID_DELIMS else ''
            if cmd in ('label', 'tag', 'hspace', 'vspace', 'kern', 'mkern', 'color'):
                self.parse_raw_text_group()
                return ''
            if cmd == 'textcolor':
                self.parse_raw_text_group()
                return self.parse_group_or_atom(required_for=tok)
            if cmd in FUNC_NAMES:
                return {'sty': ['p', cmd]}
            if cmd in GREEK_AND_SYMBOLS:
                return GREEK_AND_SYMBOLS[cmd]
            if cmd in STYLE_DIRECTIVES:
                return ''
            if self.strict:
                close = difflib.get_close_matches(cmd, sorted(KNOWN_COMMANDS), n=3)
                cands = ', '.join('\\' + c for c in close)
                hint = f'是否想输入: {cands}？' if close else ''
                raise self._err(f'未知 LaTeX 命令 \\{cmd}', 'UNKNOWN_COMMAND', self.pos - 1, hint)
            return cmd
        return tok


def parse_latex(tex: str, strict: bool = True):
    """Compile a LaTeX math string into the native.math() AST."""
    if not isinstance(tex, str) or not tex.strip():
        raise FormulaError('LaTeX 公式不能为空', code='EMPTY_FORMULA', tex=str(tex or ''))
    parser = _LatexParser(tex, strict=strict)
    ast = parser.parse_top_level()
    if not ast:
        raise FormulaError('LaTeX 公式解析为空: ' + tex, code='EMPTY_FORMULA', tex=tex)
    return ast


def validate_latex(tex: str, *, body_width_cm: float = 16.0, display: bool = True) -> dict[str, Any]:
    """Strictly validate one LaTeX expression and return structured diagnostics + width estimate."""
    try:
        ast = parse_latex(tex, strict=True)
    except FormulaError as exc:
        return {
            'ok': False,
            'error': exc.to_dict(),
            'warnings': [],
            'estimated_width_cm': None,
            'is_multiline': False,
        }
    est_cm, is_multiline = estimate_ast_width_cm(ast)
    avail_cm = max(6.0, body_width_cm - (2.2 if display else 0.0))
    warnings = []
    if display and not is_multiline and est_cm > avail_cm:
        warnings.append({
            'code': 'FORMULA_TOO_WIDE',
            'message': f'单行公式估算宽度约 {est_cm:.1f} cm，超过版心可用宽度 {avail_cm:.1f} cm，可能导致公式挤压或折行异常',
            'fix_hint': '建议使用 \\begin{aligned} ... \\\\ ... \\end{aligned} 或 \\begin{split} 拆分为多行对齐公式',
            'estimated_width_cm': round(est_cm, 2),
            'available_width_cm': round(avail_cm, 2),
        })
    return {
        'ok': True,
        'error': None,
        'warnings': warnings,
        'estimated_width_cm': round(est_cm, 2),
        'is_multiline': is_multiline,
    }


def _ast_width_em(node: Any) -> tuple[float, bool]:
    """Return (estimated_width_in_em, contains_multiline_eqArr)."""
    if isinstance(node, list):
        w = 0.0
        multi = False
        for item in node:
            iw, im = _ast_width_em(item)
            w += iw
            multi = multi or im
        return w, multi
    if isinstance(node, str):
        w = 0.0
        for ch in node:
            if '\u4e00' <= ch <= '\u9fff':
                w += 1.0
            elif ch in '=+-<>≤≥≠≈≡→←↔⇒⇔∈∉⊂⊃∪∩':
                w += 1.05
            elif ch.isdigit():
                w += 0.52
            elif ch.isspace():
                w += 0.3
            else:
                w += 0.58
        return w, False
    if not isinstance(node, dict) or len(node) != 1:
        return 0.5, False
    op, val = next(iter(node.items()))
    if op == 'sty':
        return _ast_width_em(val[1])
    if op == 'scr':
        return _ast_width_em(val[2])
    if op == 'aln':
        return _ast_width_em(val)
    if op == 'eqArr':
        row_widths = [_ast_width_em(r)[0] for r in val]
        return (max(row_widths) if row_widths else 0.0), True
    if op in ('f', 'fNoBar'):
        nw, _ = _ast_width_em(val[0])
        dw, _ = _ast_width_em(val[1])
        return max(nw, dw) + 0.45, False
    if op == 'rad':
        deg_w, _ = _ast_width_em(val[0])
        rad_w, _ = _ast_width_em(val[1])
        return rad_w + 0.9 + deg_w * 0.4, False
    if op == 'nary':
        sw, _ = _ast_width_em(val[1])
        uw, _ = _ast_width_em(val[2])
        bw, bm = _ast_width_em(val[3])
        return max(1.3, sw * 0.72, uw * 0.72) + 0.3 + bw, bm
    if op in ('sSub', 'sSup'):
        bw, bm = _ast_width_em(val[0])
        ew, _ = _ast_width_em(val[1])
        return bw + ew * 0.68, bm
    if op == 'sSubSup':
        bw, bm = _ast_width_em(val[0])
        sw, _ = _ast_width_em(val[1])
        uw, _ = _ast_width_em(val[2])
        return bw + max(sw, uw) * 0.68, bm
    if op == 'd':
        iw, im = _ast_width_em(val[2])
        return iw + (0.6 if val[0] else 0.0) + (0.6 if val[1] else 0.0), im
    if op in ('acc', 'bar'):
        return _ast_width_em(val[1])
    if op in ('limUpp', 'limLow'):
        bw, _ = _ast_width_em(val[0])
        lw, _ = _ast_width_em(val[1])
        return max(bw, lw * 0.75), False
    if op in ('m', 'mLeft'):
        ncols = len(val[0]) if val else 0
        col_max = [0.0] * ncols
        for row in val:
            for ci, cell in enumerate(row):
                cw, _ = _ast_width_em(cell)
                if cw > col_max[ci]:
                    col_max[ci] = cw
        return sum(col_max) + max(0, ncols - 1) * 1.1, len(val) > 1
    return 0.6, False


def estimate_ast_width_cm(ast: Any, font_pt: float = 12.0) -> tuple[float, bool]:
    """Estimate rendered display formula width in cm and whether it uses multiline layout."""
    em_w, is_multi = _ast_width_em(ast)
    cm_per_em = font_pt * 2.54 / 72.0
    return em_w * cm_per_em, is_multi


def latex_to_omml(parent, tex: str, strict: bool = True):
    """Append native Word OMML elements for a LaTeX math expression onto parent <m:oMath>."""
    math(parent, parse_latex(tex, strict=strict))


def inline_math(p, tex: str, strict: bool = True, recorder: list[dict[str, Any]] | None = None):
    """Insert an inline native OMML <m:oMath> formula inside paragraph p."""
    om = E('m:oMath')
    latex_to_omml(om, tex, strict=strict)
    p._p.append(om)
    if recorder is not None:
        recorder.append({'kind': 'inline', 'format': 'latex', 'source': str(tex)})
    return om


def write_formula_sources_part(doc, records: list[dict[str, Any]]) -> None:
    """Persist lossless original formula sources into a standard OOXML customXml part."""
    if not records:
        return
    root = etree.Element(f'{{{FORMULA_NS}}}cdpFormulas', nsmap={None: FORMULA_NS}, version='1')
    for idx, rec in enumerate(records, 1):
        el = etree.SubElement(root, f'{{{FORMULA_NS}}}formula')
        el.set('id', str(idx))
        el.set('kind', str(rec.get('kind', 'display')))
        el.set('format', str(rec.get('format', 'latex')))
        if rec.get('number') is not None:
            el.set('number', str(rec['number']))
        if rec.get('label'):
            el.set('label', str(rec['label']))
        if rec.get('bookmark'):
            el.set('bookmark', str(rec['bookmark']))
        el.text = str(rec.get('source', ''))
    part = XmlPart(PackURI(FORMULA_PART_URI), CT.XML, root, doc.part.package)
    doc.part.relate_to(part, CUSTOM_XML_REL)


def extract_formula_sources(docx_path: Path | str) -> list[dict[str, Any]]:
    """Read preserved original formula sources from a generated .docx file."""
    target = FORMULA_PART_URI.lstrip('/')
    with zipfile.ZipFile(docx_path) as z:
        if target not in z.namelist():
            return []
        root = etree.fromstring(z.read(target), etree.XMLParser(resolve_entities=False, no_network=True))
    out = []
    for el in root:
        if etree.QName(el).localname != 'formula':
            continue
        out.append({
            'id': int(el.get('id', 0)) if str(el.get('id', '')).isdigit() else el.get('id'),
            'kind': el.get('kind', 'display'),
            'format': el.get('format', 'latex'),
            'number': el.get('number'),
            'label': el.get('label'),
            'bookmark': el.get('bookmark'),
            'source': el.text or '',
        })
    return out


def validate_draft_formulas(d: dict[str, Any], body_width_cm: float = 16.0) -> dict[str, Any]:
    """Validate every display and inline formula in a draft JSON; fail-closed on syntax errors."""
    from citation_tokens import RICH_TOKEN, iter_text

    errors: list[dict[str, Any]] = []
    warnings: list[dict[str, Any]] = []
    total = 0

    def _check_inline_in_text(text_val: str, loc: str):
        nonlocal total
        for m in RICH_TOKEN.finditer(str(text_val)):
            tok = m.group(0)
            if tok.startswith('{math:') and tok.endswith('}'):
                total += 1
                expr = tok[6:-1]
                res = validate_latex(expr, body_width_cm=body_width_cm, display=False)
                if not res['ok']:
                    err = dict(res['error'], location=loc, kind='inline')
                    errors.append(err)

    for scope_name, blocks in (('blocks', d.get('blocks', [])), ('appendix', d.get('appendix', []))):
        eq_idx = 0
        for b_idx, blk in enumerate(blocks, 1):
            loc_base = f'{scope_name}[{b_idx}]'
            if isinstance(blk, dict) and ('latex' in blk or 'math' in blk or 'equation' in blk):
                eq_idx += 1
                total += 1
                if 'latex' in blk:
                    res = validate_latex(blk['latex'], body_width_cm=body_width_cm, display=True)
                    if not res['ok']:
                        err = dict(res['error'], location=f'{loc_base} (公式{eq_idx})', kind='display', formula_index=eq_idx)
                        errors.append(err)
                    for w in res['warnings']:
                        warnings.append(dict(w, location=f'{loc_base} (公式{eq_idx})', formula_index=eq_idx, tex=str(blk['latex'])[:120]))
                elif 'math' in blk:
                    try:
                        math(E('m:oMath'), blk['math'])
                    except Exception as exc:
                        errors.append({
                            'code': 'INVALID_MATH_AST',
                            'message': str(exc),
                            'location': f'{loc_base} (公式{eq_idx})',
                            'kind': 'display',
                            'formula_index': eq_idx,
                            'fix_hint': '核对结构化 math AST 节点类型与参数数量',
                        })
            for line in iter_text(blk):
                _check_inline_in_text(line, loc_base)

    for fn_idx, fn_text in enumerate(d.get('footnotes', []), 1):
        _check_inline_in_text(str(fn_text), f'footnotes[{fn_idx}]')

    return {'ok': not errors, 'total_formulas': total, 'errors': errors, 'warnings': warnings}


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
    tag(pr, 'widowControl')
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


def validate(doc, d, errors, warnings=None):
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
    margins = opts.get('margins', [3, 2.5, 3, 2])
    body_width_cm = 21.0 - sum(margins[2:])

    # Fail-closed formula validation on the draft (syntax, unknown commands, brackets, width)
    fcheck = validate_draft_formulas(d, body_width_cm=body_width_cm)
    for ferr in fcheck['errors']:
        hint = f"（建议：{ferr['fix_hint']}）" if ferr.get('fix_hint') else ''
        errors.append(f"公式语法错误[{ferr.get('location', '')}]: {ferr['message']}{hint}")
    if warnings is not None:
        for fwarn in fcheck['warnings']:
            warnings.append(f"公式过宽[{fwarn.get('location', '')}]: {fwarn['message']}（{fwarn.get('fix_hint', '')}）")

    # Verify OMML count matches expected total formulas
    omml_count = len(doc._element.xpath('.//m:oMath'))
    if fcheck['total_formulas'] and omml_count != fcheck['total_formulas']:
        errors.append(f'公式转换数量不符：草稿含 {fcheck["total_formulas"]} 个公式，文档仅生成 {omml_count} 个原生 OMML 公式')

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


def _check_markdown_formulas(md_path: Path, body_width_cm: float = 16.0) -> dict[str, Any]:
    raw = md_path.read_text('utf-8-sig')
    errors, warnings = [], []
    total = 0
    in_code = False
    lines = raw.splitlines()
    i = 0
    while i < len(lines):
        s = lines[i].strip()
        if s.startswith(('```', '~~~')):
            in_code = not in_code
            i += 1
            continue
        if in_code:
            i += 1
            continue
        if s.startswith('$$'):
            start = i + 1
            parts = [s[2:]]
            i += 1
            while not parts[-1].rstrip().endswith('$$'):
                if i >= len(lines):
                    errors.append({'code': 'UNCLOSED_DISPLAY_MATH', 'location': f'第{start}行', 'message': '行间公式 $$ 未闭合'})
                    break
                parts.append(lines[i])
                i += 1
            else:
                tex = '\n'.join(parts).rstrip()[:-2].strip()
                total += 1
                res = validate_latex(tex, body_width_cm=body_width_cm, display=True)
                if not res['ok']:
                    errors.append(dict(res['error'], location=f'第{start}行', kind='display'))
                for w in res['warnings']:
                    warnings.append(dict(w, location=f'第{start}行'))
            continue
        # Inline $...$
        for m in re.finditer(r'(?<!\\)\$(?!\$)(?!\s)([^$\n]+?)(?<!\s)(?<!\\)\$', lines[i]):
            expr = m.group(1)
            if re.fullmatch(r'[\d,]+(?:\.\d+)?', expr):
                continue
            if re.search(r'[\u4e00-\u9fff]', expr) and '\\text' not in expr:
                continue
            total += 1
            res = validate_latex(expr, body_width_cm=body_width_cm, display=False)
            if not res['ok']:
                errors.append(dict(res['error'], location=f'第{i+1}行', kind='inline'))
        i += 1
    return {'ok': not errors, 'file': str(md_path), 'total_formulas': total, 'errors': errors, 'warnings': warnings}


def main() -> int:
    ap = argparse.ArgumentParser(description='Strict LaTeX formula checker and DOCX formula-source extractor.')
    sub = ap.add_subparsers(dest='cmd', required=True)
    p_chk = sub.add_parser('check', help='Strictly validate LaTeX formulas in a .json/.md file or inline expression')
    p_chk.add_argument('target', help='Path to draft.json / paper.md, or a LaTeX expression when --expr is set')
    p_chk.add_argument('--expr', action='store_true', help='Treat target as a single LaTeX expression')
    p_chk.add_argument('--width', type=float, default=16.0, help='Printable body width in cm (default 16.0)')

    p_ext = sub.add_parser('extract', help='Extract preserved original LaTeX/AST formula sources from a generated .docx')
    p_ext.add_argument('docx', type=Path)

    args = ap.parse_args()
    if args.cmd == 'extract':
        items = extract_formula_sources(args.docx)
        print(json.dumps({'file': str(args.docx), 'count': len(items), 'formulas': items}, ensure_ascii=False, indent=2))
        return 0
    if args.expr:
        res = validate_latex(args.target, body_width_cm=args.width, display=True)
        print(json.dumps(res, ensure_ascii=False, indent=2))
        return 0 if res['ok'] else 1
    p = Path(args.target)
    if p.suffix.lower() == '.json':
        d = json.loads(p.read_text('utf-8-sig'))
        res = validate_draft_formulas(d, body_width_cm=args.width)
    else:
        res = _check_markdown_formulas(p, body_width_cm=args.width)
    print(json.dumps(res, ensure_ascii=False, indent=2))
    return 0 if res['ok'] else 1


if __name__ == '__main__':
    raise SystemExit(main())

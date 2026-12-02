"""Pure-Python KaTeX / LaTeX to WordprocessingML OMML (<m:oMath>) compiler."""
import argparse
import json
import re
import sys
from dataclasses import dataclass
from pathlib import Path
from lxml import etree

try:
    from . import docx_package
except ImportError:
    import docx_package

M = 'http://schemas.openxmlformats.org/officeDocument/2006/math'
W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
XML_NS = 'http://www.w3.org/XML/1998/namespace'
XML_SPACE = f'{{{XML_NS}}}space'

NSMAP = {'m': M, 'w': W}


class LatexParseError(ValueError):
    """Raised when KaTeX/LaTeX math syntax cannot be parsed cleanly."""


# ---------------------------------------------------------------------------
# Symbol, command, delimiter, and color tables
# ---------------------------------------------------------------------------

GREEK_LOWER = {
    'alpha': 'α', 'beta': 'β', 'gamma': 'γ', 'delta': 'δ',
    'epsilon': 'ϵ', 'varepsilon': 'ε', 'zeta': 'ζ', 'eta': 'η',
    'theta': 'θ', 'vartheta': 'ϑ', 'iota': 'ι', 'kappa': 'κ',
    'varkappa': 'ϰ', 'lambda': 'λ', 'mu': 'μ', 'nu': 'ν',
    'xi': 'ξ', 'omicron': 'ο', 'pi': 'π', 'varpi': 'ϖ',
    'rho': 'ρ', 'varrho': 'ϱ', 'sigma': 'σ', 'varsigma': 'ς',
    'tau': 'τ', 'upsilon': 'υ', 'phi': 'ϕ', 'varphi': 'φ',
    'chi': 'χ', 'psi': 'ψ', 'omega': 'ω',
    'digamma': 'ϝ', 'beth': 'ℶ', 'gimel': 'ℷ', 'daleth': 'ℸ',
    'aleph': 'ℵ', 'imath': 'ı', 'jmath': 'ȷ', 'ell': 'ℓ',
    'wp': '℘', 'Re': 'ℜ', 'Im': 'ℑ', 'hbar': 'ℏ', 'hslash': 'ℏ',
}

GREEK_UPPER = {
    'Alpha': 'Α', 'Beta': 'Β', 'Gamma': 'Γ', 'Delta': 'Δ',
    'Epsilon': 'Ε', 'Zeta': 'Ζ', 'Eta': 'Η', 'Theta': 'Θ',
    'Iota': 'Ι', 'Kappa': 'Κ', 'Lambda': 'Λ', 'Mu': 'Μ',
    'Nu': 'Ν', 'Xi': 'Ξ', 'Omicron': 'Ο', 'Pi': 'Π',
    'Rho': 'Ρ', 'Sigma': 'Σ', 'Tau': 'Τ', 'Upsilon': 'Υ',
    'Phi': 'Φ', 'Chi': 'Χ', 'Psi': 'Ψ', 'Omega': 'Ω',
    'varGamma': 'Γ', 'varDelta': 'Δ', 'varTheta': 'Θ', 'varLambda': 'Λ',
    'varXi': 'Ξ', 'varPi': 'Π', 'varSigma': 'Σ', 'varUpsilon': 'Υ',
    'varPhi': 'Φ', 'varPsi': 'Ψ', 'varOmega': 'Ω',
}

MATH_SYMBOLS = {
    **GREEK_LOWER,
    **GREEK_UPPER,
    # Relations & comparisons
    'le': '≤', 'leq': '≤', 'leqslant': '⩽', 'leqq': '≦',
    'ge': '≥', 'geq': '≥', 'geqslant': '⩾', 'geqq': '≧',
    'ne': '≠', 'neq': '≠', 'lt': '<', 'gt': '>',
    'll': '≪', 'gg': '≫', 'lll': '⋘', 'ggg': '⋙',
    'approx': '≈', 'approxeq': '≊', 'cong': '≅', 'equiv': '≡',
    'sim': '∼', 'simeq': '≃', 'asymp': '≍', 'propto': '∝',
    'doteq': '≐', 'triangleq': '≜', 'coloneqq': '≔', 'eqqcolon': '≕',
    'prec': '≺', 'succ': '≻', 'preceq': '≼', 'succeq': '≽',
    'parallel': '∥', 'perp': '⊥', 'mid': '∣', 'nmid': '∤',
    'models': '⊨', 'vdash': '⊢', 'dashv': '⊣',
    'notin': '∉', 'in': '∈', 'ni': '∋', 'owns': '∋',
    'subset': '⊂', 'supset': '⊃', 'subseteq': '⊆', 'supseteq': '⊇',
    'subsetneq': '⊊', 'supsetneq': '⊋', 'nsubseteq': '⊈', 'nsupseteq': '⊉',
    'sqsubset': '⊏', 'sqsupset': '⊐', 'sqsubseteq': '⊑', 'sqsupseteq': '⊒',
    'smile': '⌣', 'frown': '⌢', 'bowtie': '⋈',
    # Binary operators
    'times': '×', 'div': '÷', 'cdot': '⋅', 'centerdot': '⋅',
    'ast': '∗', 'star': '⋆', 'circ': '∘', 'bullet': '∙',
    'pm': '±', 'mp': '∓', 'oplus': '⊕', 'ominus': '⊖',
    'otimes': '⊗', 'oslash': '⊘', 'odot': '⊙',
    'cup': '∪', 'cap': '∩', 'uplus': '⊎', 'sqcup': '⊔', 'sqcap': '⊓',
    'setminus': '∖', 'smallsetminus': '∖', 'wr': '≀',
    'vee': '∨', 'lor': '∨', 'wedge': '∧', 'land': '∧',
    'dagger': '†', 'ddagger': '‡', 'amalg': '⨿', 'triangle': '△',
    'bigtriangleup': '△', 'bigtriangledown': '▽', 'diamond': '◇',
    # Arrows
    'to': '→', 'rightarrow': '→', 'gets': '←', 'leftarrow': '←',
    'leftrightarrow': '↔', 'mapsto': '↦', 'longmapsto': '⟼',
    'longrightarrow': '⟶', 'longleftarrow': '⟵', 'longleftrightarrow': '⟷',
    'Rightarrow': '⇒', 'implies': '⇒', 'Leftarrow': '⇐',
    'Leftrightarrow': '⇔', 'iff': '⇔',
    'Longrightarrow': '⟹', 'Longleftarrow': '⟸', 'Longleftrightarrow': '⟺',
    'uparrow': '↑', 'downarrow': '↓', 'updownarrow': '↕',
    'Uparrow': '⇑', 'Downarrow': '⇓', 'Updownarrow': '⇕',
    'nearrow': '↗', 'searrow': '↘', 'swarrow': '↙', 'nwarrow': '↖',
    'hookrightarrow': '↪', 'hookleftarrow': '↩',
    'rightharpoonup': '⇀', 'rightharpoondown': '⇁',
    'leftharpoonup': '↼', 'leftharpoondown': '⇃',
    'rightleftharpoons': '⇌',
    # Logic, sets, calculus, geometry, misc
    'forall': '∀', 'exists': '∃', 'nexists': '∄',
    'neg': '¬', 'lnot': '¬', 'emptyset': '∅', 'varnothing': '∅',
    'infty': '∞', 'partial': '∂', 'nabla': '∇',
    'therefore': '∴', 'because': '∵', 'qed': '∎', 'blacksquare': '■',
    'square': '□', 'Box': '□', 'angle': '∠', 'measuredangle': '∡',
    'top': '⊤', 'bot': '⊥', 'prime': '′', 'backprime': '‵',
    'surd': '√', 'degree': '°', 'checkmark': '✓',
    'dots': '…', 'ldots': '…', 'cdots': '⋯', 'vdots': '⋮', 'ddots': '⋱',
    'dotsb': '⋯', 'dotsc': '…', 'dotsi': '⋯', 'dotsm': '⋯', 'dotso': '…',
    'colon': ':', 'vert': '|', 'Vert': '‖', 'lvert': '|', 'rvert': '|',
    'lVert': '‖', 'rVert': '‖', '|': '‖', 'backslash': '\\',
    'langle': '⟨', 'rangle': '⟩', 'lceil': '⌈', 'rceil': '⌉',
    'lfloor': '⌊', 'rfloor': '⌋',
    # Blackboard shortcuts common in KaTeX / academic docs
    'R': 'ℝ', 'N': 'ℕ', 'Z': 'ℤ', 'Q': 'ℚ', 'C': 'ℂ',
    # Escaped punctuation
    '%': '%', '&': '&', '#': '#', '_': '_', '$': '$', '{': '{', '}': '}',
}

TEXT_ESCAPES = {
    '%': '%', '&': '&', '#': '#', '_': '_', '$': '$', '{': '{', '}': '}',
    '\\': '\\', ' ': ' ', ',': '\u2009', ':': '\u205f', ';': '\u2004', '!': '',
}

SPACING_COMMANDS = {
    ',': '\u2009',
    'thinspace': '\u2009',
    ':': '\u205f',
    'medspace': '\u205f',
    ';': '\u2004',
    'thickspace': '\u2004',
    '!': '',
    'negthinspace': '',
    ' ': '\u00a0',
    'quad': '\u2001',
    'qquad': '\u2001\u2001',
    'enspace': '\u2002',
    'enskip': '\u2002',
    'space': ' ',
}

UPRIGHT_FUNCTIONS = {
    'sin', 'cos', 'tan', 'cot', 'sec', 'csc',
    'arcsin', 'arccos', 'arctan', 'arccot', 'arcsec', 'arccsc',
    'sinh', 'cosh', 'tanh', 'coth', 'sech', 'csch',
    'ln', 'log', 'lg', 'exp', 'det', 'dim', 'gcd', 'lcm',
    'hom', 'ker', 'deg', 'arg', 'Pr', 'sgn', 'tr', 'rank',
    'mod', 'bmod',
}

LIMIT_FUNCTIONS = {
    'lim': 'lim',
    'limsup': 'lim sup',
    'liminf': 'lim inf',
    'sup': 'sup',
    'inf': 'inf',
    'max': 'max',
    'min': 'min',
    'argmax': 'arg max',
    'argmin': 'arg min',
}

NARY_OPERATORS = {
    'sum': ('∑', 'undOvr'),
    'prod': ('∏', 'undOvr'),
    'coprod': ('∐', 'undOvr'),
    'int': ('∫', 'subSup'),
    'iint': ('∬', 'subSup'),
    'iiint': ('∭', 'subSup'),
    'oint': ('∮', 'subSup'),
    'oiint': ('∯', 'subSup'),
    'bigcup': ('⋃', 'undOvr'),
    'bigcap': ('⋂', 'undOvr'),
    'bigoplus': ('⨁', 'undOvr'),
    'bigotimes': ('⨂', 'undOvr'),
    'bigsqcup': ('⨆', 'undOvr'),
    'bigvee': ('⋁', 'undOvr'),
    'bigwedge': ('⋀', 'undOvr'),
    'biguplus': ('⨄', 'undOvr'),
}

ACCENTS = {
    'hat': '\u0302',
    'widehat': '\u0302',
    'tilde': '\u0303',
    'widetilde': '\u0303',
    'bar': '\u0304',
    'vec': '\u20d7',
    'overrightarrow': '\u20d7',
    'overleftarrow': '\u20d6',
    'dot': '\u0307',
    'ddot': '\u0308',
    'dddot': '\u20db',
    'acute': '\u0301',
    'grave': '\u0300',
    'breve': '\u0306',
    'check': '\u030c',
    'mathring': '\u030a',
}

BLACKBOARD_CHARS = {
    'C': 'ℂ', 'H': 'ℍ', 'N': 'ℕ', 'P': 'ℙ',
    'Q': 'ℚ', 'R': 'ℝ', 'Z': 'ℤ', 'E': '𝔼',
    'F': '𝔽', '1': '𝟙',
}

COLOR_NAMES = {
    'black': '000000',
    'white': 'FFFFFF',
    'red': 'C00000',
    'blue': '0044AA',
    'green': '008000',
    'gray': '666666',
    'grey': '666666',
    'orange': 'D96B00',
    'purple': '7030A0',
    'teal': '008080',
    'navy': '000080',
    'maroon': '800000',
    'brown': '7F4F24',
    'cyan': '008B8B',
    'magenta': 'A000A0',
}

DELIM_CHARS = {
    '(': '(', ')': ')', '[': '[', ']': ']', '|': '|', '/': '/', '.': '',
    '{': '{', '}': '}',
    'lbrace': '{', 'rbrace': '}',
    'lvert': '|', 'rvert': '|', 'vert': '|',
    'lVert': '‖', 'rVert': '‖', 'Vert': '‖',
    'langle': '⟨', 'rangle': '⟩',
    'lfloor': '⌊', 'rfloor': '⌋',
    'lceil': '⌈', 'rceil': '⌉',
    'backslash': '\\',
}

SIZING_PREFIXES = {
    'big', 'Big', 'bigg', 'Bigg',
    'bigl', 'bigr', 'bigm', 'Bigl', 'Bigr', 'Bigm',
    'biggl', 'biggr', 'biggm', 'Biggl', 'Biggr', 'Biggm',
}

MATRIX_DELIMS = {
    'matrix': ('', ''),
    'smallmatrix': ('', ''),
    'pmatrix': ('(', ')'),
    'bmatrix': ('[', ']'),
    'Bmatrix': ('{', '}'),
    'vmatrix': ('|', '|'),
    'Vmatrix': ('‖', '‖'),
}

CASE_ENVS = {
    'cases': ('{', ''),
    'dcases': ('{', ''),
    'rcases': ('', '}'),
}

ALIGN_ENVS = {
    'aligned', 'align', 'align*', 'gathered', 'gather', 'gather*',
    'split', 'equation', 'equation*', 'multline', 'multline*',
}

BINARY_STOP_SYMBOLS = {
    '+', '-', '=', '<', '>', ',', ';',
    'le', 'leq', 'leqslant', 'ge', 'geq', 'geqslant',
    'ne', 'neq', 'approx', 'equiv', 'sim', 'simeq', 'cong', 'propto',
    'to', 'rightarrow', 'leftarrow', 'leftrightarrow', 'Rightarrow', 'implies', 'iff',
    'pm', 'mp', 'lt', 'gt', 'in', 'notin', 'subset', 'subseteq', 'supset', 'supseteq',
}

TEXT_STYLE_CMDS = {'text', 'textrm', 'mbox', 'hbox', 'textbf', 'textit'}
MATH_FONT_CMDS = {
    'mathrm', 'operatorname', 'operatorname*', 'mathbf', 'boldsymbol',
    'bm', 'mathit', 'mathbb', 'mathcal', 'mathfrak', 'mathsf', 'mathtt',
}

_TAG_RE = re.compile(r'\\tag\*?\{([^{}]*)\}')


# ---------------------------------------------------------------------------
# Delimiter splitting & helper utilities
# ---------------------------------------------------------------------------

def _is_escaped(text, pos):
    backslashes = 0
    idx = pos - 1
    while idx >= 0 and text[idx] == '\\':
        backslashes += 1
        idx -= 1
    return (backslashes % 2) == 1


def _find_closing_dollar(text, start):
    """Find matching single '$' closing delimiter using currency-safe rules."""
    n = len(text)
    i = start
    while i < n:
        ch = text[i]
        if ch == '\\' and i + 1 < n:
            i += 2
            continue
        if ch == '$' and (i + 1 >= n or text[i + 1] != '$'):
            prev_ch = text[i - 1]
            next_ch = text[i + 1] if i + 1 < n else ''
            if not prev_ch.isspace() and not (next_ch and next_ch.isdigit()):
                return i
        if ch == '\n':
            # Do not span blank lines with inline $...$
            if i + 1 < n and text[i + 1] == '\n':
                return -1
        i += 1
    return -1


def _find_closing_seq(text, start, seq):
    n = len(text)
    seq_len = len(seq)
    i = start
    while i <= n - seq_len:
        if text[i] == '\\':
            if text.startswith(seq, i):
                return i
            i += 2
            continue
        if text.startswith(seq, i):
            return i
        i += 1
    return -1


def split_math_segments(text):
    """Split mixed prose and KaTeX/LaTeX delimiters into ('text'|'inline'|'display', val) tuples."""
    if not text:
        return [('text', '')]
    if '$' not in text and '\\(' not in text and '\\[' not in text:
        return [('text', text)]

    segments = []
    buf = []
    i = 0
    n = len(text)
    found_math = False

    def _flush_text():
        if buf:
            segments.append(('text', ''.join(buf)))
            buf.clear()

    while i < n:
        ch = text[i]
        if ch == '\\' and i + 1 < n:
            nxt = text[i + 1]
            if nxt == '(':
                end = _find_closing_seq(text, i + 2, '\\)')
                if end != -1:
                    inner = text[i + 2:end]
                    if inner.strip():
                        _flush_text()
                        segments.append(('inline', inner.strip()))
                        found_math = True
                        i = end + 2
                        continue
            elif nxt == '[':
                end = _find_closing_seq(text, i + 2, '\\]')
                if end != -1:
                    inner = text[i + 2:end]
                    if inner.strip():
                        _flush_text()
                        segments.append(('display', inner.strip()))
                        found_math = True
                        i = end + 2
                        continue
            buf.append(text[i:i + 2])
            i += 2
            continue

        if ch == '$' and not _is_escaped(text, i):
            if i + 1 < n and text[i + 1] == '$':
                end = _find_closing_seq(text, i + 2, '$$')
                if end != -1:
                    inner = text[i + 2:end]
                    if inner.strip():
                        _flush_text()
                        segments.append(('display', inner.strip()))
                        found_math = True
                        i = end + 2
                        continue
            else:
                # Single '$': currency-safe opening check
                next_ch = text[i + 1] if i + 1 < n else ''
                if next_ch and not next_ch.isspace() and next_ch != '$':
                    end = _find_closing_dollar(text, i + 1)
                    if end != -1:
                        inner = text[i + 1:end]
                        if inner.strip():
                            _flush_text()
                            segments.append(('inline', inner.strip()))
                            found_math = True
                            i = end + 1
                            continue
        buf.append(ch)
        i += 1

    _flush_text()
    if not found_math:
        return [('text', text)]
    return [
        ('text', val.replace('\\$', '$')) if kind == 'text' else (kind, val)
        for kind, val in segments
    ]


def has_math(text):
    """Return True if text contains at least one inline or display math segment."""
    if not text or ('$' not in text and '\\(' not in text and '\\[' not in text):
        return False
    return any(kind != 'text' for kind, _ in split_math_segments(text))


def approx_visual_length(text):
    """Approximate visual character count of text containing LaTeX math for table column sizing."""
    raw = str(text or '')
    if not has_math(raw):
        return len(raw)
    total = 0
    for kind, val in split_math_segments(raw):
        if kind == 'text':
            total += len(val)
        else:
            cleaned = re.sub(r'\\(?:left|right|big[lrm]?|Big[lrm]?|frac|dfrac|tfrac|sqrt|text|mathrm|mathbf|mathbb|mathcal)\b', '', val)
            cleaned = re.sub(r'\\[A-Za-z]+', 'x', cleaned)
            cleaned = re.sub(r'[{}$^_]', '', cleaned)
            total += max(1, len(cleaned.strip()))
    return total


def extract_tag(latex):
    """Extract optional \\tag{...} / \\tag*{...} from display LaTeX, returning (cleaned, tag_text)."""
    if not latex or '\\tag' not in latex:
        return (latex or '').strip(), None
    tag_text = None

    def _repl(match):
        nonlocal tag_text
        raw_match = match.group(0)
        inner = match.group(1).strip()
        if raw_match.startswith('\\tag*'):
            tag_text = inner
        else:
            tag_text = inner if (inner.startswith('(') and inner.endswith(')')) else f'({inner})'
        return ''

    cleaned = _TAG_RE.sub(_repl, latex, count=1).strip()
    return cleaned, tag_text


# ---------------------------------------------------------------------------
# Tokenizer & style state
# ---------------------------------------------------------------------------

@dataclass(frozen=True)
class Token:
    kind: str  # 'cmd', 'char', 'lbrace', 'rbrace', 'sub', 'sup', 'amp', 'nl', 'prime'
    value: str
    pos: int


@dataclass(frozen=True)
class RenderStyle:
    math_font: str = 'Cambria Math'
    text_font: str = 'Times New Roman'
    color: str | None = '000000'
    size_pt: float | None = None
    display: bool = False
    strict: bool = False
    normal: bool = False
    script: str | None = None   # 'script' | 'fraktur' | 'double-struck' | 'sans-serif' | 'monospace'
    sty: str | None = None      # 'p' | 'b' | 'i' | 'bi'
    bold: bool = False
    italic: bool = False

    def replace(self, **kwargs):
        data = {
            'math_font': self.math_font,
            'text_font': self.text_font,
            'color': self.color,
            'size_pt': self.size_pt,
            'display': self.display,
            'strict': self.strict,
            'normal': self.normal,
            'script': self.script,
            'sty': self.sty,
            'bold': self.bold,
            'italic': self.italic,
        }
        data.update(kwargs)
        return RenderStyle(**data)


def _tokenize(latex):
    tokens = []
    i = 0
    n = len(latex)
    while i < n:
        ch = latex[i]
        if ch.isspace():
            i += 1
            continue
        if ch == '\\':
            if i + 1 >= n:
                raise LatexParseError(f'Trailing backslash at position {i}')
            nxt = latex[i + 1]
            if nxt == '\\':
                tokens.append(Token('nl', '\\\\', i))
                i += 2
                continue
            if nxt.isalpha():
                j = i + 2
                while j < n and latex[j].isalpha():
                    j += 1
                cmd = latex[i + 1:j]
                if j < n and latex[j] == '*' and cmd in ('operatorname', 'tag'):
                    cmd += '*'
                    j += 1
                tokens.append(Token('cmd', cmd, i))
                i = j
                continue
            tokens.append(Token('cmd', nxt, i))
            i += 2
            continue
        if ch == '{':
            tokens.append(Token('lbrace', '{', i))
            i += 1
        elif ch == '}':
            tokens.append(Token('rbrace', '}', i))
            i += 1
        elif ch == '_':
            tokens.append(Token('sub', '_', i))
            i += 1
        elif ch == '^':
            tokens.append(Token('sup', '^', i))
            i += 1
        elif ch == '&':
            tokens.append(Token('amp', '&', i))
            i += 1
        elif ch == "'":
            j = i
            while j < n and latex[j] == "'":
                j += 1
            tokens.append(Token('prime', latex[i:j], i))
            i = j
        elif ch == '~':
            tokens.append(Token('cmd', ' ', i))
            i += 1
        else:
            tokens.append(Token('char', ch, i))
            i += 1
    return tokens


# ---------------------------------------------------------------------------
# OMML Element builders (strict ECMA-376 child ordering)
# ---------------------------------------------------------------------------

def _m_el(tag, attrs=None):
    el = etree.Element(f'{{{M}}}{tag}', nsmap=NSMAP)
    for k, v in (attrs or {}).items():
        el.set(f'{{{M}}}{k}', str(v))
    return el


def _w_el(tag, attrs=None):
    el = etree.Element(f'{{{W}}}{tag}', nsmap=NSMAP)
    for k, v in (attrs or {}).items():
        el.set(f'{{{W}}}{k}', str(v))
    return el


def _make_w_rpr(style):
    font_name = style.text_font if style.normal else style.math_font
    rpr = _w_el('rPr')
    if font_name:
        rpr.append(_w_el('rFonts', {
            'ascii': font_name, 'hAnsi': font_name,
            'cs': font_name, 'eastAsia': font_name,
        }))
    if style.bold:
        rpr.append(_w_el('b'))
    if style.italic:
        rpr.append(_w_el('i'))
    if style.color:
        rpr.append(_w_el('color', {'val': style.color}))
    if style.size_pt is not None:
        half_pt = str(max(2, int(round(style.size_pt * 2))))
        rpr.append(_w_el('sz', {'val': half_pt}))
        rpr.append(_w_el('szCs', {'val': half_pt}))
    return rpr if len(rpr) > 0 else None


def _make_run(text, style, *, aln=False):
    r = _m_el('r')
    mrpr = _m_el('rPr')
    if style.normal:
        mrpr.append(_m_el('nor'))
    if style.script:
        mrpr.append(_m_el('scr', {'val': style.script}))
    if style.sty and not style.normal:
        mrpr.append(_m_el('sty', {'val': style.sty}))
    if aln:
        mrpr.append(_m_el('aln'))
    if len(mrpr) > 0:
        r.append(mrpr)
    wrpr = _make_w_rpr(style)
    if wrpr is not None:
        r.append(wrpr)
    t = _m_el('t')
    t.text = text
    if text and (text[0].isspace() or text[-1].isspace() or '  ' in text):
        t.set(XML_SPACE, 'preserve')
    r.append(t)
    return r


def _wrap_container(tag, nodes, style):
    el = _m_el(tag)
    coalesced = _coalesce_runs(nodes) if nodes else []
    if coalesced:
        for node in coalesced:
            el.append(node)
    else:
        el.append(_make_run('', style))
    return el


def _coalesce_runs(nodes):
    """Merge adjacent <m:r> nodes that share identical <m:rPr> and <w:rPr> properties."""
    merged = []
    for node in nodes:
        if (
            merged
            and etree.QName(node).localname == 'r'
            and etree.QName(merged[-1]).localname == 'r'
        ):
            prev = merged[-1]
            p_mrpr = prev.find(f'{{{M}}}rPr')
            c_mrpr = node.find(f'{{{M}}}rPr')
            p_wrpr = prev.find(f'{{{W}}}rPr')
            c_wrpr = node.find(f'{{{W}}}rPr')
            p_t = prev.find(f'{{{M}}}t')
            c_t = node.find(f'{{{M}}}t')
            same_mrpr = (p_mrpr is None and c_mrpr is None) or (
                p_mrpr is not None and c_mrpr is not None
                and etree.tostring(p_mrpr) == etree.tostring(c_mrpr)
            )
            same_wrpr = (p_wrpr is None and c_wrpr is None) or (
                p_wrpr is not None and c_wrpr is not None
                and etree.tostring(p_wrpr) == etree.tostring(c_wrpr)
            )
            if same_mrpr and same_wrpr and p_t is not None and c_t is not None:
                is_aln = (p_mrpr is not None and p_mrpr.find(f'{{{M}}}aln') is not None)
                if not is_aln:
                    combined = (p_t.text or '') + (c_t.text or '')
                    p_t.text = combined
                    if combined and (combined[0].isspace() or combined[-1].isspace() or '  ' in combined):
                        p_t.set(XML_SPACE, 'preserve')
                    continue
        merged.append(node)
    return merged


def _resolve_color(raw):
    key = raw.strip()
    if key.lower() in COLOR_NAMES:
        return COLOR_NAMES[key.lower()]
    hex_val = key.lstrip('#').upper()
    if len(hex_val) == 6 and all(c in '0123456789ABCDEF' for c in hex_val):
        return hex_val
    return None


def _map_math_char(ch, style):
    if style.script == 'double-struck' and ch in BLACKBOARD_CHARS:
        return BLACKBOARD_CHARS[ch], style.replace(script=None, sty='p')
    if ch == '-' and not style.normal:
        return '\u2212', style
    if not style.normal and ord(ch) > 127 and ch.isalpha() and ch not in GREEK_LOWER.values() and ch not in GREEK_UPPER.values():
        # Non-ASCII alphabetic (e.g. Vietnamese) outside \text should render with text font upright
        return ch, style.replace(normal=True)
    return ch, style


# ---------------------------------------------------------------------------
# Recursive-descent parser -> OMML element list
# ---------------------------------------------------------------------------

class _Parser:
    def __init__(self, latex, style):
        self.latex = latex
        self.tokens = _tokenize(latex)
        self.pos = 0
        self.root_style = style

    def peek(self, offset=0):
        idx = self.pos + offset
        return self.tokens[idx] if idx < len(self.tokens) else None

    def advance(self):
        tok = self.tokens[self.pos]
        self.pos += 1
        return tok

    def parse_all(self):
        rows = []
        while True:
            nodes = self._parse_seq(self.root_style, stop_kinds={'nl'})
            rows.append(_coalesce_runs(nodes))
            tok = self.peek()
            if tok is not None and tok.kind == 'nl':
                self.advance()
                self._read_optional_bracket_raw()
                continue
            break
        if self.pos < len(self.tokens):
            tok = self.peek()
            if tok.kind == 'rbrace':
                raise LatexParseError(f'Unmatched closing brace at position {tok.pos}')
            raise LatexParseError(f'Unexpected token {tok.value!r} at position {tok.pos}')
        if len(rows) > 1:
            if not rows[-1]:
                rows.pop()
            if len(rows) > 1:
                eq_arr = _m_el('eqArr')
                for r in rows:
                    eq_arr.append(_wrap_container('e', r, self.root_style))
                return [eq_arr]
        return rows[0] if rows else []

    def _read_balanced_raw(self):
        """Read a {...} raw text block (for \\text{...}, \\begin{env}, \\textcolor{...})."""
        tok = self.peek()
        if tok is None:
            raise LatexParseError('Expected braced argument at end of input')
        if tok.kind != 'lbrace':
            self.advance()
            return tok.value
        start_idx = tok.pos + 1
        depth = 0
        while self.pos < len(self.tokens):
            cur = self.advance()
            if cur.kind == 'lbrace':
                depth += 1
            elif cur.kind == 'rbrace':
                depth -= 1
                if depth == 0:
                    return self.latex[start_idx:cur.pos]
        raise LatexParseError(f'Unclosed "{{" starting at position {start_idx - 1}')

    def _read_optional_bracket_raw(self):
        tok = self.peek()
        if tok is None or tok.kind != 'char' or tok.value != '[':
            return None
        self.advance()
        start_idx = tok.pos + 1
        depth = 0
        while self.pos < len(self.tokens):
            cur = self.advance()
            if cur.kind == 'lbrace':
                depth += 1
            elif cur.kind == 'rbrace' and depth > 0:
                depth -= 1
            elif depth == 0 and cur.kind == 'char' and cur.value == ']':
                return self.latex[start_idx:cur.pos]
        raise LatexParseError(f'Unclosed "[" starting at position {start_idx - 1}')

    def _read_optional_bracket_nodes(self, style):
        tok = self.peek()
        if tok is None or tok.kind != 'char' or tok.value != '[':
            return None
        self.advance()
        nodes = []
        while True:
            cur = self.peek()
            if cur is None:
                raise LatexParseError(f'Unclosed "[" starting at position {tok.pos}')
            if cur.kind == 'char' and cur.value == ']':
                self.advance()
                return nodes
            nodes.extend(self._parse_seq(style, stop_kinds={'rbrace'}, stop_chars={']'}))
            if self.peek() and self.peek().kind == 'char' and self.peek().value == ']':
                self.advance()
                return nodes
            if self.peek() is None or self.peek().kind == 'rbrace':
                raise LatexParseError(f'Unclosed "[" starting at position {tok.pos}')

    def _parse_arg(self, style):
        tok = self.peek()
        if tok is None:
            raise LatexParseError('Missing required argument at end of formula')
        if tok.kind == 'lbrace':
            self.advance()
            nodes = self._parse_seq(style, stop_kinds={'rbrace'})
            if self.peek() is None or self.peek().kind != 'rbrace':
                raise LatexParseError(f'Unclosed "{{" starting at position {tok.pos}')
            self.advance()
            return nodes
        atom = self._parse_atom(style)
        return [atom] if atom is not None else []

    def _parse_text_arg(self, style):
        raw = self._read_balanced_raw()
        out = []
        i = 0
        n = len(raw)
        buf = []

        def _flush():
            if buf:
                out.append(_make_run(''.join(buf), style))
                buf.clear()

        while i < n:
            ch = raw[i]
            if ch == '\\' and i + 1 < n:
                nxt = raw[i + 1]
                if nxt in TEXT_ESCAPES:
                    buf.append(TEXT_ESCAPES[nxt])
                    i += 2
                    continue
                if nxt.isalpha():
                    j = i + 2
                    while j < n and raw[j].isalpha():
                        j += 1
                    cmd = raw[i + 1:j]
                    if cmd in SPACING_COMMANDS:
                        buf.append(SPACING_COMMANDS[cmd])
                        i = j
                        continue
                    if cmd in MATH_SYMBOLS:
                        buf.append(MATH_SYMBOLS[cmd])
                        i = j
                        continue
                buf.append(nxt)
                i += 2
                continue
            if ch == '$':
                # Inline math inside \text{...}
                end = _find_closing_dollar(raw, i + 1)
                if end != -1:
                    _flush()
                    sub_nodes = _Parser(raw[i + 1:end], style.replace(normal=False, bold=False, italic=False)).parse_all()
                    out.extend(sub_nodes)
                    i = end + 1
                    continue
            buf.append(ch)
            i += 1
        _flush()
        return out or [_make_run('', style)]

    def _parse_seq(self, style, *, stop_kinds, stop_cmds=None, stop_chars=None, stop_infix=False):
        stop_cmds = stop_cmds or set()
        stop_chars = stop_chars or set()
        nodes = []
        cur_style = style

        while self.pos < len(self.tokens):
            tok = self.peek()
            if tok.kind in stop_kinds:
                break
            if tok.kind == 'char' and tok.value in stop_chars:
                break
            if tok.kind == 'cmd':
                if tok.value in stop_cmds:
                    break
                if stop_infix and tok.value in ('over', 'choose', 'atop'):
                    break
                if tok.value in ('over', 'choose', 'atop'):
                    self.advance()
                    den = self._parse_seq(cur_style, stop_kinds=stop_kinds, stop_cmds=stop_cmds, stop_chars=stop_chars)
                    f_el = _make_fraction(nodes, den, cur_style, bar=(tok.value == 'over'))
                    if tok.value == 'choose':
                        return [_make_delimiter('(', ')', [f_el])]
                    return [f_el]
                if tok.value == 'color':
                    self.advance()
                    cname = self._read_balanced_raw()
                    hex_col = _resolve_color(cname)
                    if hex_col:
                        cur_style = cur_style.replace(color=hex_col)
                    continue
                if tok.value == 'displaystyle':
                    self.advance()
                    cur_style = cur_style.replace(display=True)
                    continue
                if tok.value in ('textstyle', 'scriptstyle', 'scriptscriptstyle'):
                    self.advance()
                    cur_style = cur_style.replace(display=False)
                    continue
                if tok.value in ('limits', 'nolimits'):
                    self.advance()
                    continue
                if tok.value in ('nonumber', 'notag'):
                    self.advance()
                    continue
                if tok.value in ('tag', 'tag*'):
                    self.advance()
                    self._read_balanced_raw()
                    continue

            node = self._parse_scripted_atom(cur_style)
            if node is not None:
                if isinstance(node, list):
                    nodes.extend(node)
                else:
                    nodes.append(node)
        return nodes

    def _parse_scripted_atom(self, style):
        atom = self._parse_atom(style)
        if atom is None:
            return None
        if isinstance(atom, list):
            # Multi-node group (e.g. \text{...} or \textcolor{...}{...})
            if len(atom) == 1:
                atom = atom[0]
            else:
                return atom
        return self._attach_scripts(atom, style)

    def _attach_scripts(self, base, style):
        while self.pos < len(self.tokens):
            primes = []
            while self.peek() and self.peek().kind == 'prime':
                primes.append(self.advance().value)
            prime_str = ''.join(primes)
            prime_unicode = ''
            if prime_str:
                count = len(prime_str)
                prime_unicode = (count // 3) * '‴' + {0: '', 1: '′', 2: '″'}[count % 3]

            sub_nodes = None
            sup_nodes = None
            has_sub = False
            has_sup = False

            while self.peek() and self.peek().kind in ('sub', 'sup'):
                tok = self.advance()
                if tok.kind == 'sub':
                    if has_sub:
                        raise LatexParseError(f'Double subscript at position {tok.pos}')
                    has_sub = True
                    sub_nodes = self._parse_arg(style)
                else:
                    if has_sup:
                        raise LatexParseError(f'Double superscript at position {tok.pos}')
                    has_sup = True
                    sup_nodes = self._parse_arg(style)

            if prime_unicode:
                p_run = _make_run(prime_unicode, style)
                sup_nodes = [p_run] + (sup_nodes or [])
                has_sup = True

            if not has_sub and not has_sup:
                break

            base_tag = etree.QName(base).localname
            if base_tag == 'groupChr' and has_sup and not has_sub:
                base = _make_lim('limUpp', [base], sup_nodes, style)
            elif base_tag == 'groupChr' and has_sub and not has_sup:
                base = _make_lim('limLow', [base], sub_nodes, style)
            elif has_sub and has_sup:
                base = _make_script('sSubSup', [base], sub_nodes, sup_nodes, style)
            elif has_sub:
                base = _make_script('sSub', [base], sub_nodes, None, style)
            else:
                base = _make_script('sSup', [base], None, sup_nodes, style)
        return base

    def _parse_atom(self, style):
        tok = self.peek()
        if tok is None:
            return None
        if tok.kind == 'lbrace':
            self.advance()
            inner = self._parse_seq(style, stop_kinds={'rbrace'})
            if self.peek() is None or self.peek().kind != 'rbrace':
                raise LatexParseError(f'Unclosed "{{" starting at position {tok.pos}')
            self.advance()
            if not inner:
                return _make_run('', style)
            if len(inner) == 1:
                return inner[0]
            # Wrap multi-node group only when scripted; otherwise return list
            nxt = self.peek()
            if nxt and nxt.kind in ('sub', 'sup', 'prime'):
                return _make_delimiter('', '', inner)
            return inner

        if tok.kind == 'char':
            self.advance()
            ch, mapped_style = _map_math_char(tok.value, style)
            return _make_run(ch, mapped_style)

        if tok.kind == 'prime':
            self.advance()
            count = len(tok.value)
            u = (count // 3) * '‴' + {0: '', 1: '′', 2: '″'}[count % 3]
            return _make_run(u, style)

        if tok.kind in ('sub', 'sup'):
            # Leading script without base (e.g. {}_n C_k without braces)
            return _make_run('', style)

        if tok.kind == 'cmd':
            return self._parse_command(style)

        raise LatexParseError(f'Unexpected token {tok.value!r} at position {tok.pos}')

    def _read_delim_char(self):
        tok = self.peek()
        if tok is None:
            raise LatexParseError('Expected delimiter at end of input')
        self.advance()
        if tok.kind == 'cmd' and tok.value == '|':
            return '‖'
        if tok.kind in ('char', 'cmd') and tok.value in DELIM_CHARS:
            return DELIM_CHARS[tok.value]
        raise LatexParseError(f'Unsupported delimiter {tok.value!r} at position {tok.pos}')

    def _parse_command(self, style):
        tok = self.advance()
        cmd = tok.value

        if cmd in SPACING_COMMANDS:
            txt = SPACING_COMMANDS[cmd]
            return _make_run(txt, style.replace(sty='p')) if txt else None

        if cmd in TEXT_STYLE_CMDS:
            t_style = style.replace(
                normal=True,
                bold=(cmd == 'textbf') or style.bold,
                italic=(cmd == 'textit') or style.italic,
            )
            return self._parse_text_arg(t_style)

        if cmd in MATH_FONT_CMDS:
            if cmd in ('mathrm', 'operatorname', 'operatorname*'):
                sub_style = style.replace(normal=True)
            elif cmd == 'mathbf':
                sub_style = style.replace(sty='b', bold=True)
            elif cmd in ('boldsymbol', 'bm'):
                sub_style = style.replace(sty='bi', bold=True, italic=True)
            elif cmd == 'mathit':
                sub_style = style.replace(sty='i', italic=True)
            elif cmd == 'mathbb':
                sub_style = style.replace(script='double-struck', sty='p')
            elif cmd == 'mathcal':
                sub_style = style.replace(script='script')
            elif cmd == 'mathfrak':
                sub_style = style.replace(script='fraktur')
            elif cmd == 'mathsf':
                sub_style = style.replace(script='sans-serif', sty='p')
            else:
                sub_style = style.replace(script='monospace', sty='p')
            nodes = self._parse_arg(sub_style)
            if cmd == 'operatorname*':
                return self._attach_limit_op(nodes, style, force_display=True)
            return nodes

        if cmd == 'textcolor':
            cname = self._read_balanced_raw()
            hex_col = _resolve_color(cname)
            c_style = style.replace(color=hex_col) if hex_col else style
            return self._parse_arg(c_style)

        if cmd in ('frac', 'dfrac', 'tfrac', 'cfrac'):
            f_style = style.replace(display=(cmd in ('dfrac', 'cfrac') or style.display))
            num = self._parse_arg(f_style)
            den = self._parse_arg(f_style)
            return _make_fraction(num, den, style, bar=True)

        if cmd in ('binom', 'dbinom', 'tbinom'):
            num = self._parse_arg(style)
            den = self._parse_arg(style)
            return _make_delimiter('(', ')', [_make_fraction(num, den, style, bar=False)])

        if cmd == 'genfrac':
            left_d = self._read_balanced_raw().strip() or ''
            right_d = self._read_balanced_raw().strip() or ''
            thick = self._read_balanced_raw().strip()
            self._read_balanced_raw()  # style arg
            num = self._parse_arg(style)
            den = self._parse_arg(style)
            bar = thick not in ('0', '0pt', '0px', '0em')
            frac = _make_fraction(num, den, style, bar=bar)
            if left_d or right_d:
                ld = '' if left_d == '.' else left_d
                rd = '' if right_d == '.' else right_d
                return _make_delimiter(ld, rd, [frac])
            return frac

        if cmd == 'sqrt':
            deg = self._read_optional_bracket_nodes(style)
            expr = self._parse_arg(style)
            return _make_radical(expr, deg, style)

        if cmd in NARY_OPERATORS:
            return self._parse_nary(cmd, style)

        if cmd in LIMIT_FUNCTIONS:
            run = _make_run(LIMIT_FUNCTIONS[cmd], style.replace(sty='p'))
            return self._attach_limit_op([run], style)

        if cmd in UPRIGHT_FUNCTIONS:
            return _make_run(cmd, style.replace(sty='p'))

        if cmd == 'pmod':
            arg = self._parse_arg(style)
            return [
                _make_run(' (mod ', style.replace(sty='p')),
                *arg,
                _make_run(')', style.replace(sty='p')),
            ]

        if cmd == 'left':
            return self._parse_left_right(style, tok.pos)

        if cmd == 'right':
            raise LatexParseError(f'Unmatched \\right at position {tok.pos}')

        if cmd in SIZING_PREFIXES:
            dch = self._read_delim_char()
            return _make_run(dch, style.replace(sty='p')) if dch else None

        if cmd in ACCENTS:
            body = self._parse_arg(style)
            return _make_accent(ACCENTS[cmd], body, style)

        if cmd in ('overline', 'underline'):
            body = self._parse_arg(style)
            return _make_bar(body, style, pos='top' if cmd == 'overline' else 'bot')

        if cmd in ('overbrace', 'underbrace'):
            body = self._parse_arg(style)
            is_top = cmd == 'overbrace'
            return _make_group_chr(
                body, style,
                chr_val='\u23de' if is_top else '\u23df',
                pos='top' if is_top else 'bot',
                vert_jc='bot' if is_top else 'top',
            )

        if cmd in ('overset', 'stackrel'):
            top_nodes = self._parse_arg(style)
            base_nodes = self._parse_arg(style)
            return _make_lim('limUpp', base_nodes, top_nodes, style)

        if cmd == 'underset':
            bot_nodes = self._parse_arg(style)
            base_nodes = self._parse_arg(style)
            return _make_lim('limLow', base_nodes, bot_nodes, style)

        if cmd in ('xrightarrow', 'xleftarrow'):
            bot_nodes = self._read_optional_bracket_nodes(style)
            top_nodes = self._parse_arg(style)
            arrow = _make_run('→' if cmd == 'xrightarrow' else '←', style)
            node = _make_lim('limUpp', [arrow], top_nodes, style)
            if bot_nodes is not None:
                node = _make_lim('limLow', [node], bot_nodes, style)
            return node

        if cmd == 'boxed':
            body = self._parse_arg(style)
            box = _m_el('borderBox')
            box.append(_wrap_container('e', body, style))
            return box

        if cmd in ('phantom', 'hphantom', 'vphantom'):
            body = self._parse_arg(style)
            ph = _m_el('phant')
            ph_pr = _m_el('phantPr')
            ph_pr.append(_m_el('show', {'val': '0'}))
            ph.append(ph_pr)
            ph.append(_wrap_container('e', body, style))
            return ph

        if cmd == 'begin':
            return self._parse_environment(style, tok.pos)

        if cmd == 'end':
            raise LatexParseError(f'Unmatched \\end at position {tok.pos}')

        if cmd in MATH_SYMBOLS:
            return _make_run(MATH_SYMBOLS[cmd], style)

        if style.strict:
            raise LatexParseError(f'Unsupported LaTeX command \\{cmd} at position {tok.pos}')
        return _make_run(cmd, style.replace(sty='p'))

    def _consume_term(self, style):
        """Consume one multiplicative operand term (used for <m:nary> and <m:func> bodies)."""
        expr_nodes = []
        paren_depth = 0
        while self.pos < len(self.tokens):
            nxt = self.peek()
            if nxt.kind in ('rbrace', 'amp', 'nl'):
                break
            if nxt.kind == 'char':
                if nxt.value in ('(', '['):
                    paren_depth += 1
                elif nxt.value in (')', ']'):
                    if paren_depth == 0:
                        break
                    paren_depth -= 1
                elif paren_depth == 0 and nxt.value in BINARY_STOP_SYMBOLS:
                    break
            if nxt.kind == 'cmd' and (
                nxt.value in ('right', 'end', 'over', 'choose', 'atop')
                or (paren_depth == 0 and nxt.value in BINARY_STOP_SYMBOLS)
            ):
                break
            item = self._parse_scripted_atom(style)
            if item is not None:
                if isinstance(item, list):
                    expr_nodes.extend(item)
                else:
                    expr_nodes.append(item)
        return expr_nodes

    def _attach_limit_op(self, base_nodes, style, force_display=False):
        use_undovr = force_display or style.display
        if self.peek() and self.peek().kind == 'cmd' and self.peek().value in ('limits', 'nolimits'):
            use_undovr = self.advance().value == 'limits'
        base = base_nodes[0] if len(base_nodes) == 1 else _make_delimiter('', '', base_nodes, style=style)
        sub_nodes = None
        sup_nodes = None
        while self.peek() and self.peek().kind in ('sub', 'sup'):
            tok = self.advance()
            if tok.kind == 'sub':
                sub_nodes = self._parse_arg(style)
            else:
                sup_nodes = self._parse_arg(style)
        if sub_nodes is None and sup_nodes is None:
            return base
        if use_undovr:
            fname_node = base
            if sub_nodes is not None:
                fname_node = _make_lim('limLow', [fname_node], sub_nodes, style)
            if sup_nodes is not None:
                fname_node = _make_lim('limUpp', [fname_node], sup_nodes, style)
        else:
            tag = 'sSubSup' if (sub_nodes and sup_nodes) else ('sSub' if sub_nodes else 'sSup')
            fname_node = _make_script(tag, [base], sub_nodes, sup_nodes, style)
        expr_nodes = self._consume_term(style)
        if not expr_nodes:
            return fname_node
        func = _m_el('func')
        func.append(_wrap_container('fName', [fname_node], style))
        func.append(_wrap_container('e', expr_nodes, style))
        return func

    def _parse_nary(self, cmd, style):
        chr_val, default_loc = NARY_OPERATORS[cmd]
        lim_loc = default_loc if style.display else 'subSup'
        if self.peek() and self.peek().kind == 'cmd' and self.peek().value in ('limits', 'nolimits'):
            lim_loc = 'undOvr' if self.advance().value == 'limits' else 'subSup'

        sub_nodes = None
        sup_nodes = None
        while self.peek() and self.peek().kind in ('sub', 'sup'):
            tok = self.advance()
            if tok.kind == 'sub':
                sub_nodes = self._parse_arg(style)
            else:
                sup_nodes = self._parse_arg(style)

        expr_nodes = self._consume_term(style)

        nary = _m_el('nary')
        pr = _m_el('naryPr')
        pr.append(_m_el('chr', {'val': chr_val}))
        pr.append(_m_el('limLoc', {'val': lim_loc}))
        pr.append(_m_el('subHide', {'val': '0' if sub_nodes is not None else '1'}))
        pr.append(_m_el('supHide', {'val': '0' if sup_nodes is not None else '1'}))
        nary.append(pr)
        nary.append(_wrap_container('sub', sub_nodes or [], style))
        nary.append(_wrap_container('sup', sup_nodes or [], style))
        nary.append(_wrap_container('e', expr_nodes, style))
        return nary

    def _parse_left_right(self, style, start_pos):
        beg = self._read_delim_char()
        chunks = [[]]
        middle_chars = []

        while self.pos < len(self.tokens):
            tok = self.peek()
            if tok.kind == 'cmd' and tok.value == 'right':
                self.advance()
                end = self._read_delim_char()
                if len(chunks) > 1 and len(set(middle_chars)) == 1:
                    return _make_delimiter(beg, end, chunks, sep=middle_chars[0], style=style, multi=True)
                flat = []
                for idx, chunk in enumerate(chunks):
                    if idx > 0:
                        flat.append(_make_run(middle_chars[idx - 1], style))
                    flat.extend(chunk)
                return _make_delimiter(beg, end, flat, style=style)
            if tok.kind == 'cmd' and tok.value == 'middle':
                self.advance()
                middle_chars.append(self._read_delim_char() or '|')
                chunks.append([])
                continue
            item = self._parse_scripted_atom(style)
            if item is not None:
                if isinstance(item, list):
                    chunks[-1].extend(item)
                else:
                    chunks[-1].append(item)

        raise LatexParseError(f'Unclosed \\left starting at position {start_pos}')

    def _parse_environment(self, style, start_pos):
        env = self._read_balanced_raw().strip()
        col_aligns = None
        if env == 'array':
            spec = self._read_balanced_raw()
            col_aligns = [{'l': 'left', 'c': 'center', 'r': 'right'}[ch] for ch in spec if ch in ('l', 'c', 'r')]

        rows = [[]]
        cur_cell = []
        while self.pos < len(self.tokens):
            tok = self.peek()
            if tok.kind == 'cmd' and tok.value == 'end':
                self.advance()
                end_env = self._read_balanced_raw().strip()
                if end_env != env:
                    raise LatexParseError(f'Mismatched environment \\begin{{{env}}} ... \\end{{{end_env}}}')
                rows[-1].append(cur_cell)
                if len(rows) > 1 and len(rows[-1]) == 1 and not rows[-1][0]:
                    rows.pop()
                return self._build_env_node(env, rows, col_aligns, style)
            if tok.kind == 'amp':
                self.advance()
                rows[-1].append(cur_cell)
                cur_cell = []
                continue
            if tok.kind == 'nl':
                self.advance()
                self._read_optional_bracket_raw()  # optional \\[4pt]
                rows[-1].append(cur_cell)
                rows.append([])
                cur_cell = []
                continue
            if tok.kind == 'cmd' and tok.value == 'hline':
                self.advance()
                continue
            if tok.kind == 'cmd' and tok.value in ('nonumber', 'notag'):
                self.advance()
                continue
            if tok.kind == 'cmd' and tok.value in ('tag', 'tag*'):
                self.advance()
                self._read_balanced_raw()
                continue
            item = self._parse_scripted_atom(style)
            if item is not None:
                if isinstance(item, list):
                    cur_cell.extend(item)
                else:
                    cur_cell.append(item)

        raise LatexParseError(f'Unclosed \\begin{{{env}}} starting at position {start_pos}')

    def _build_env_node(self, env, rows, col_aligns, style):
        if env in MATRIX_DELIMS or env in CASE_ENVS or env == 'array':
            n_cols = max((len(r) for r in rows), default=1)
            m = _m_el('m')
            m_pr = _m_el('mPr')
            m_pr.append(_m_el('plcHide', {'val': '1'}))
            mcs = _m_el('mcs')
            if env in CASE_ENVS:
                mc = _m_el('mc')
                mc_pr = _m_el('mcPr')
                mc_pr.append(_m_el('count', {'val': str(n_cols)}))
                mc_pr.append(_m_el('mcJc', {'val': 'left'}))
                mc.append(mc_pr)
                mcs.append(mc)
            elif col_aligns:
                for c_idx in range(n_cols):
                    jc = col_aligns[c_idx] if c_idx < len(col_aligns) else 'center'
                    mc = _m_el('mc')
                    mc_pr = _m_el('mcPr')
                    mc_pr.append(_m_el('count', {'val': '1'}))
                    mc_pr.append(_m_el('mcJc', {'val': jc}))
                    mc.append(mc_pr)
                    mcs.append(mc)
            else:
                mc = _m_el('mc')
                mc_pr = _m_el('mcPr')
                mc_pr.append(_m_el('count', {'val': str(n_cols)}))
                mc_pr.append(_m_el('mcJc', {'val': 'center'}))
                mc.append(mc_pr)
                mcs.append(mc)
            m_pr.append(mcs)
            m.append(m_pr)

            for r in rows:
                mr = _m_el('mr')
                for c_idx in range(n_cols):
                    cell_nodes = r[c_idx] if c_idx < len(r) else []
                    mr.append(_wrap_container('e', cell_nodes, style))
                m.append(mr)

            if env in MATRIX_DELIMS:
                beg, end = MATRIX_DELIMS[env]
                return _make_delimiter(beg, end, [m], style=style) if (beg or end) else m
            if env in CASE_ENVS:
                beg, end = CASE_ENVS[env]
                return _make_delimiter(beg, end, [m], style=style)
            return m

        if env in ALIGN_ENVS:
            eq_arr = _m_el('eqArr')
            for r in rows:
                line_nodes = []
                for c_idx, cell_nodes in enumerate(r):
                    if c_idx > 0:
                        if not line_nodes:
                            # Provide an invisible left operand so LibreOffice StarMath does not emit '?' before leading '='
                            line_nodes.append(_make_run('\u200b', style.replace(normal=True)))
                        line_nodes.append(_make_run('', style, aln=True))
                    line_nodes.extend(cell_nodes)
                eq_arr.append(_wrap_container('e', line_nodes, style))
            return eq_arr

        raise LatexParseError(f'Unsupported LaTeX environment: {env}')


# ---------------------------------------------------------------------------
# OMML compound node factories
# ---------------------------------------------------------------------------

def _make_fraction(num, den, style, *, bar=True):
    f = _m_el('f')
    fpr = _m_el('fPr')
    fpr.append(_m_el('type', {'val': 'bar' if bar else 'noBar'}))
    f.append(fpr)
    f.append(_wrap_container('num', num, style))
    f.append(_wrap_container('den', den, style))
    return f


def _make_radical(expr, deg, style):
    rad = _m_el('rad')
    rpr = _m_el('radPr')
    rpr.append(_m_el('degHide', {'val': '0' if deg is not None else '1'}))
    rad.append(rpr)
    rad.append(_wrap_container('deg', deg or [], style))
    rad.append(_wrap_container('e', expr, style))
    return rad


def _make_script(tag, base, sub, sup, style):
    el = _m_el(tag)
    el.append(_wrap_container('e', base, style))
    if sub is not None:
        el.append(_wrap_container('sub', sub, style))
    if sup is not None:
        el.append(_wrap_container('sup', sup, style))
    return el


def _make_delimiter(beg, end, content, *, sep=None, style=None, multi=False):
    style = style or RenderStyle()
    d = _m_el('d')
    dpr = _m_el('dPr')
    dpr.append(_m_el('begChr', {'val': beg}))
    if sep is not None:
        dpr.append(_m_el('sepChr', {'val': sep}))
    dpr.append(_m_el('endChr', {'val': end}))
    d.append(dpr)
    if multi:
        for chunk in content:
            d.append(_wrap_container('e', chunk, style))
    else:
        d.append(_wrap_container('e', content, style))
    return d


def _make_accent(chr_val, body, style):
    acc = _m_el('acc')
    apr = _m_el('accPr')
    apr.append(_m_el('chr', {'val': chr_val}))
    acc.append(apr)
    acc.append(_wrap_container('e', body, style))
    return acc


def _make_bar(body, style, *, pos='top'):
    bar = _m_el('bar')
    bpr = _m_el('barPr')
    bpr.append(_m_el('pos', {'val': pos}))
    bar.append(bpr)
    bar.append(_wrap_container('e', body, style))
    return bar


def _make_group_chr(body, style, *, chr_val, pos, vert_jc):
    gc = _m_el('groupChr')
    gpr = _m_el('groupChrPr')
    gpr.append(_m_el('chr', {'val': chr_val}))
    gpr.append(_m_el('pos', {'val': pos}))
    gpr.append(_m_el('vertJc', {'val': vert_jc}))
    gc.append(gpr)
    gc.append(_wrap_container('e', body, style))
    return gc


def _make_lim(tag, base, lim, style):
    el = _m_el(tag)
    el.append(_wrap_container('e', base, style))
    el.append(_wrap_container('lim', lim, style))
    return el


# ---------------------------------------------------------------------------
# Public compilation API
# ---------------------------------------------------------------------------

def latex_to_omml(
    latex,
    *,
    display=False,
    size_pt=None,
    math_font='Cambria Math',
    text_font='Times New Roman',
    color='000000',
    strict=False,
):
    """Compile a KaTeX/LaTeX math expression into an OOXML <m:oMath> element."""
    if not isinstance(latex, str) or not latex.strip():
        raise LatexParseError('LaTeX math expression must be a non-empty string')
    cleaned, _ = extract_tag(latex.strip())
    if not cleaned:
        raise LatexParseError('LaTeX math expression contains no formula body')

    style = RenderStyle(
        math_font=math_font,
        text_font=text_font,
        color=color.upper() if color else None,
        size_pt=size_pt,
        display=display,
        strict=strict,
    )
    nodes = _Parser(cleaned, style).parse_all()
    omath = _m_el('oMath')
    for node in nodes:
        omath.append(node)
    if len(omath) == 0:
        omath.append(_make_run('', style))
    return omath


def latex_to_omml_para(
    latex,
    *,
    align='center',
    size_pt=None,
    math_font='Cambria Math',
    text_font='Times New Roman',
    color='000000',
    strict=False,
):
    """Compile a display KaTeX/LaTeX expression into an OOXML <m:oMathPara> element."""
    if align not in ('left', 'center', 'right'):
        raise ValueError(f'Unsupported math alignment: {align}')
    omath = latex_to_omml(
        latex,
        display=True,
        size_pt=size_pt,
        math_font=math_font,
        text_font=text_font,
        color=color,
        strict=strict,
    )
    para = _m_el('oMathPara')
    pr = _m_el('oMathParaPr')
    pr.append(_m_el('jc', {'val': align}))
    para.append(pr)
    para.append(omath)
    return para


# ---------------------------------------------------------------------------
# CLI entrypoint (`vndocs math`)
# ---------------------------------------------------------------------------

def main(argv=None):
    """CLI entrypoint for `vndocs math`."""
    docx_package.ensure_utf8_stdio()
    parser = argparse.ArgumentParser(
        prog='vndocs math',
        description='Convert or validate KaTeX/LaTeX math formulas as native Word OMML.',
    )
    parser.add_argument('latex', help='LaTeX / KaTeX expression (without outer $...$)')
    parser.add_argument('--display', action='store_true', help='Compile as display equation (<m:oMathPara>)')
    parser.add_argument('--align', default='center', choices=('left', 'center', 'right'), help='Display alignment')
    parser.add_argument('--number', help='Optional equation label such as "(1)" for display math')
    parser.add_argument('--size-pt', type=float, default=13.0, help='Font size in pt (default: 13)')
    parser.add_argument('--strict', action='store_true', help='Reject unknown LaTeX commands')
    parser.add_argument('--check', action='store_true', help='Validate syntax and print JSON status')
    parser.add_argument('--docx', help='Write a preview A4 academic .docx containing the formula')
    args = parser.parse_args(argv)

    cleaned, auto_tag = extract_tag(args.latex)
    number = args.number if args.number is not None else auto_tag
    try:
        elem = (
            latex_to_omml_para(cleaned, align=args.align, size_pt=args.size_pt, strict=args.strict)
            if args.display else
            latex_to_omml(cleaned, display=False, size_pt=args.size_pt, strict=args.strict)
        )
    except LatexParseError as exc:
        if args.check or args.docx:
            print(json.dumps({'ok': False, 'error': str(exc)}, ensure_ascii=False, indent=2))
            return 1
        print(f'LaTeX syntax error: {exc}', file=sys.stderr)
        return 1

    if args.docx:
        from docx import Document
        try:
            from . import build_docx
        except ImportError:
            import build_docx

        out = Path(args.docx)
        if out.suffix.lower() != '.docx':
            parser.error('--docx output path must end with .docx')
        doc = Document()
        build_docx.setup_document(doc, profile='academic')
        build_docx.add_math(
            doc, args.latex, display=args.display, number=number,
            align=args.align, size_pt=args.size_pt,
        )
        out.parent.mkdir(parents=True, exist_ok=True)
        doc.save(out)
        print(json.dumps({
            'ok': True, 'output': str(out),
            'display': args.display, 'number': number,
        }, ensure_ascii=False, indent=2))
        return 0

    if args.check:
        print(json.dumps({
            'ok': True,
            'tag': etree.QName(elem).localname,
            'display': args.display,
            'number': number,
        }, ensure_ascii=False, indent=2))
        return 0

    print(etree.tostring(elem, encoding='unicode', pretty_print=True))
    return 0


if __name__ == '__main__':
    raise SystemExit(main())

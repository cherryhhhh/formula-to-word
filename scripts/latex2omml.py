#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""LaTeX math -> OMML (Office Math) / MathML 3, zero third-party dependencies.

OMML is the native, editable equation format used by Word (and readable by WPS).
MathML 3 Presentation MathML is what Word accepts from the CF_HTML clipboard.

Both renderers share one LaTeX parser (AST), so a single conversion produces
consistent output for DOCX export and clipboard paste.

CLI (mainly for debugging):
    python latex2omml.py --omml   '\\frac{-b\\pm\\sqrt{b^2-4ac}}{2a}'
    python latex2omml.py --mathml '\\sum_{i=1}^{n} i'
    python latex2omml.py --ast    'x^2'
"""
from __future__ import annotations

import argparse
import json
import re
import sys
from dataclasses import dataclass, field
from xml.sax.saxutils import escape as _xesc

M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
MATHML_NS = "http://www.w3.org/1998/Math/MathML"


def xe(s: str) -> str:
    """XML-escape text and attribute values."""
    return _xesc(str(s), {'"': '&quot;', "'": '&apos;'})


# --------------------------------------------------------------------------- #
# Symbol tables
# --------------------------------------------------------------------------- #
GREEK = {
    'alpha': 'α', 'beta': 'β', 'gamma': 'γ', 'delta': 'δ', 'epsilon': 'ϵ',
    'varepsilon': 'ε', 'zeta': 'ζ', 'eta': 'η', 'theta': 'θ', 'vartheta': 'ϑ',
    'iota': 'ι', 'kappa': 'κ', 'varkappa': 'ϰ', 'lambda': 'λ', 'mu': 'μ',
    'nu': 'ν', 'xi': 'ξ', 'omicron': 'ο', 'pi': 'π', 'varpi': 'ϖ',
    'rho': 'ρ', 'varrho': 'ϱ', 'sigma': 'σ', 'varsigma': 'ς', 'tau': 'τ',
    'upsilon': 'υ', 'phi': 'ϕ', 'varphi': 'φ', 'chi': 'χ', 'psi': 'ψ',
    'omega': 'ω',
    'Gamma': 'Γ', 'Delta': 'Δ', 'Theta': 'Θ', 'Lambda': 'Λ', 'Xi': 'Ξ',
    'Pi': 'Π', 'Sigma': 'Σ', 'Upsilon': 'Υ', 'Phi': 'Φ', 'Psi': 'Ψ',
    'Omega': 'Ω',
}
for _g in ('Gamma', 'Delta', 'Theta', 'Lambda', 'Xi', 'Pi', 'Sigma',
           'Upsilon', 'Phi', 'Psi', 'Omega'):
    GREEK['var' + _g] = GREEK[_g]

SYMBOLS = {
    # binary operators
    'pm': '±', 'mp': '∓', 'times': '×', 'div': '÷', 'cdot': '⋅', 'ast': '∗',
    'star': '⋆', 'circ': '∘', 'bullet': '∙', 'diamond': '⋄', 'oplus': '⊕',
    'ominus': '⊖', 'otimes': '⊗', 'oslash': '⊘', 'odot': '⊙', 'cap': '∩',
    'cup': '∪', 'uplus': '⊎', 'sqcap': '⊓', 'sqcup': '⊔', 'vee': '∨',
    'wedge': '∧', 'setminus': '∖', 'wr': '≀', 'dagger': '†',
    'ddagger': '‡', 'amalg': '⨿', 'barwedge': '⊼', 'veebar': '⊻',
    'dotplus': '∔', 'ltimes': '⋉', 'rtimes': '⋊', 'divideontimes': '⋇',
    'triangleleft': '◁', 'triangleright': '▷', 'intercal': '⊺',
    # relations
    'leq': '≤', 'le': '≤', 'geq': '≥', 'ge': '≥', 'neq': '≠', 'ne': '≠',
    'equiv': '≡', 'sim': '∼', 'simeq': '≃', 'approx': '≈', 'cong': '≅',
    'll': '≪', 'gg': '≫', 'subset': '⊂', 'supset': '⊃',
    'subseteq': '⊆', 'supseteq': '⊇', 'in': '∈', 'ni': '∋',
    'notin': '∉', 'mid': '∣', 'parallel': '∥', 'perp': '⊥',
    'vdash': '⊢', 'dashv': '⊣', 'prec': '≺', 'succ': '≻',
    'preceq': '⪯', 'succeq': '⪰', 'propto': '∝', 'therefore': '∴',
    'because': '∵', 'bowtie': '⋈', 'Join': '⋈', 'smile': '⌣',
    'frown': '⌢', 'models': '⊨', 'doteq': '≐', 'leqslant': '⩽',
    'geqslant': '⩾', 'lesssim': '≲', 'gtrsim': '≳', 'lll': '⋘',
    'ggg': '⋙', 'ncong': '≇', 'ngeq': '≱', 'nleq': '≰',
    'nsim': '≁', 'nprec': '⊀', 'nsucc': '⊁', 'nsubseteq': '⊈',
    'nsupseteq': '⊉', 'nparallel': '∦', 'nmid': '∤', 'subsetneq': '⊊',
    # arrows
    'leftarrow': '←', 'gets': '←', 'rightarrow': '→', 'to': '→',
    'Leftarrow': '⇐', 'Rightarrow': '⇒', 'leftrightarrow': '↔',
    'Leftrightarrow': '⇔', 'uparrow': '↑', 'downarrow': '↓',
    'Uparrow': '⇑', 'Downarrow': '⇓', 'updownarrow': '↕',
    'Updownarrow': '⇕', 'mapsto': '↦', 'longmapsto': '⟼',
    'longleftarrow': '⟵', 'longrightarrow': '⟶', 'longleftrightarrow': '⟷',
    'Longleftarrow': '⟸', 'implies': '⟹', 'iff': '⟺',
    'hookrightarrow': '↪', 'hookleftarrow': '↩', 'nearrow': '↗',
    'searrow': '↘', 'nwarrow': '↖', 'swarrow': '↙',
    'rightharpoonup': '⇀', 'rightharpoondown': '⇁',
    'leftharpoonup': '↼', 'leftharpoondown': '↽',
    'rightleftharpoons': '⇌', 'leftrightharpoons': '⇋',
    'rightsquigarrow': '⇝', 'nleftarrow': '↚', 'nrightarrow': '↛',
    'nleftrightarrow': '↮', 'nLeftarrow': '⇍', 'nRightarrow': '⇏',
    'nLeftrightarrow': '⇎',
    # dots / misc
    'ldots': '…', 'dots': '…', 'cdots': '⋯', 'vdots': '⋮',
    'ddots': '⋱', 'dotsb': '⋯', 'dotsc': '…', 'dotsi': '⋯',
    'dotsm': '⋯', 'dotso': '…',
    'infty': '∞', 'partial': '∂', 'nabla': '∇', 'forall': '∀',
    'exists': '∃', 'nexists': '∄', 'emptyset': '∅', 'varnothing': '∅',
    'aleph': 'ℵ', 'beth': 'ב', 'ell': 'ℓ', 'wp': '℘', 'Re': 'ℜ',
    'Im': 'ℑ', 'hbar': 'ħ', 'imath': 'ı', 'jmath': 'ȷ',
    'prime': '′', 'angle': '∠', 'measuredangle': '∡', 'top': '⊤',
    'bot': '⊥', 'neg': '¬', 'lnot': '¬', 'complement': '∁',
    'square': '□', 'blacksquare': '■', 'triangle': '△',
    'blacktriangle': '▴', 'lozenge': '◊', 'bigstar': '★',
    'checkmark': '✓', 'mho': '℧', 'backslash': '\\',
    'Vert': '‖', '|:': '‖', 'bigcirc': '◯', 'clubsuit': '♣',
    'diamondsuit': '♢', 'heartsuit': '♡', 'spadesuit': '♠',
    'flat': '♭', 'natural': '♮', 'sharp': '♯',
    # delimiters
    'langle': '⟨', 'rangle': '⟩', 'lceil': '⌈', 'rceil': '⌉',
    'lfloor': '⌊', 'rfloor': '⌋', 'lvert': '|', 'rvert': '|',
    'lVert': '‖', 'rVert': '‖', 'lbrace': '{', 'rbrace': '}',
    'lbrack': '[', 'rbrack': ']', 'ulcorner': '┌', 'urcorner': '┐',
    'llcorner': '└', 'lrcorner': '┘', 'lgroup': '⟮', 'rgroup': '⟯',
    'lmoustache': '⎰', 'rmoustache': '⎱',
    # spacing
    'quad': '\u2003', 'qquad': '\u2003\u2003', ',': '\u2009',
    ':': '\u205f', ';': '\u2004', '!': '\u200b', 'enspace': '\u2002',
    'medspace': '\u205f', 'thickspace': '\u2004', 'negthinspace': '\u200b',
    'space': ' ', 'nbsp': '\u00a0', ' ': ' ',
    # literal punctuation commands
    '{': '{', '}': '}', '$': '$', '%': '%', '#': '#', '&': '&',
    '_': '_', '|': '‖',
}
# spacing-like commands are plain text, not math italic
PLAIN_CMDS = {'quad', 'qquad', ',', ':', ';', '!', 'enspace', 'medspace',
              'thickspace', 'negthinspace', 'space', 'nbsp'}

NARY = {
    'sum': '∑', 'prod': '∏', 'coprod': '∐', 'int': '∫', 'iint': '∬',
    'iiint': '∭', 'iiiint': '⨌', 'oint': '∮', 'oiint': '∯',
    'oiiint': '∰', 'bigcap': '⋂', 'bigcup': '⋃', 'bigvee': '⋁',
    'bigwedge': '⋀', 'bigoplus': '⨁', 'bigotimes': '⨂',
    'bigodot': '⨀', 'biguplus': '⨄', 'bigsqcup': '⨆',
    'bigsqcap': '⨅', 'pvint': '⨍',
}

FUNCS = {
    'arccos', 'arcsin', 'arctan', 'arg', 'cos', 'cosh', 'cot', 'coth',
    'csc', 'deg', 'det', 'dim', 'exp', 'gcd', 'hom', 'ker', 'lg', 'ln',
    'log', 'Pr', 'sec', 'sin', 'sinh', 'tan', 'tanh', 'operatorname',
}
LIM_FUNCS = {
    'lim': 'lim', 'liminf': 'lim inf', 'limsup': 'lim sup', 'sup': 'sup',
    'inf': 'inf', 'min': 'min', 'max': 'max', 'injlim': 'inj lim',
    'projlim': 'proj lim', 'varliminf': 'lim', 'varlimsup': 'lim',
}

ACCENTS = {
    'hat': '\u0302', 'widehat': '\u0302', 'check': '\u030c',
    'tilde': '\u0303', 'widetilde': '\u0303', 'acute': '\u0301',
    'grave': '\u0300', 'dot': '\u0307', 'ddot': '\u0308',
    'dddot': '\u20db', 'ddddot': '\u20dc', 'breve': '\u0306',
    'bar': '\u0305', 'vec': '\u20d7', 'mathring': '\u030a',
    'overbrace': '⏞', 'underbrace': '⏟',
    'overrightarrow': '→', 'overleftarrow': '←',
    'overleftrightarrow': '↔', 'underrightarrow': '→',
    'underleftarrow': '←',
}

STYLE_ALPHA_BASE = {
    'mathbf': (0x1D400, 0x1D41A, 0x1D7CE),
    'mathbb': (0x1D538, 0x1D552, 0x1D7D8),
    'mathcal': (0x1D49C, None, None),
    'mathscr': (0x1D49C, None, None),
    'mathfrak': (0x1D504, 0x1D51E, None),
    'mathsf': (0x1D5A0, 0x1D5BA, 0x1D7E2),
    'mathtt': (0x1D670, 0x1D68A, 0x1D7F6),
    'mathit': (0x1D434, 0x1D44E, None),
}
STYLE_OMML = {
    'mathrm': 'p', 'textrm': 'p', 'textnormal': 'p', 'text': 'p',
    'mbox': 'p', 'hbox': 'p', 'operatorname': 'p',
    'mathbf': 'b', 'textbf': 'b', 'boldsymbol': 'bi', 'bm': 'bi',
    'mathit': 'i', 'textit': 'i', 'emph': 'i', 'mathsf': 'p',
    'mathtt': 'p', 'mathbb': 'p', 'mathcal': 'p', 'mathfrak': 'p',
}
# characters that must render upright inside math
UPRIGHT_RE = re.compile(r'[0-9+\-=<>(){}\[\],.;:!?/|"\'≈≤≥≠±×÷∈∉⊂⊃⊆⊇∀∃∞∂∇∑∏∫]')


def math_alpha(ch: str, style: str) -> str | None:
    bases = STYLE_ALPHA_BASE.get(style)
    if not bases:
        return None
    if 'A' <= ch <= 'Z':
        return chr(bases[0] + ord(ch) - ord('A')) if bases[0] else None
    if 'a' <= ch <= 'z':
        return chr(bases[1] + ord(ch) - ord('a')) if bases[1] else None
    if '0' <= ch <= '9':
        return chr(bases[2] + ord(ch) - ord('0')) if bases[2] else None
    return None


# --------------------------------------------------------------------------- #
# AST
# --------------------------------------------------------------------------- #
@dataclass
class Node:
    kind: str
    a: object = None
    b: object = None
    c: object = None
    d: object = None
    meta: dict = field(default_factory=dict)


def seq(items):
    return Node('seq', list(items))


def run(text: str, plain: bool = False, style: str | None = None, nor: bool = False):
    return Node('run', text, meta={'plain': plain, 'style': style, 'nor': nor})


def empty():
    return seq([])


# --------------------------------------------------------------------------- #
# Tokenizer
# --------------------------------------------------------------------------- #
def tokenize(src: str):
    toks, i, n = [], 0, len(src)
    while i < n:
        ch = src[i]
        if ch.isspace():
            i += 1
            continue
        if ch == '\\':
            if i + 1 >= n:
                toks.append(('chars', '\\'))
                i += 1
                continue
            d = src[i + 1]
            if d == '\\':
                toks.append(('newline', None))
                i += 2
                continue
            if d.isalpha():
                j = i + 1
                while j < n and src[j].isalpha():
                    j += 1
                name = src[i + 1:j]
                if name in ('begin', 'end'):
                    k = j
                    while k < n and src[k].isspace():
                        k += 1
                    if k < n and src[k] == '{':
                        e = src.find('}', k + 1)
                        if e != -1:
                            toks.append((name, src[k + 1:e].strip()))
                            i = e + 1
                            continue
                toks.append(('cmd', name))
                i = j
                continue
            toks.append(('cmd', d))
            i += 2
            continue
        if ch in '{}^_&':
            toks.append((ch, None))
            i += 1
            continue
        j, buf = i, []
        while j < n and src[j] not in '\\{}^_&' and not src[j].isspace():
            buf.append(src[j])
            j += 1
        toks.append(('chars', ''.join(buf)))
        i = j
    return toks


# --------------------------------------------------------------------------- #
# Parser
# --------------------------------------------------------------------------- #
class ParseResult:
    def __init__(self, node, warnings):
        self.node, self.warnings = node, warnings


class Parser:
    def __init__(self, toks):
        self.toks, self.pos, self.warnings = toks, 0, []

    def peek(self, off=0):
        k = self.pos + off
        return self.toks[k] if k < len(self.toks) else (None, None)

    def next(self):
        t = self.peek()
        self.pos += 1
        return t

    def warn(self, msg):
        if msg not in self.warnings:
            self.warnings.append(msg)

    # -- groups -----------------------------------------------------------
    def parse_group(self):
        """Consume '{' ... '}' and return a node."""
        self.next()  # '{'
        node, _ = self.parse_sequence(stop={'}'})
        if self.peek()[0] == '}':
            self.next()
        return node

    def parse_arg(self):
        """One command argument: braced group, or exactly ONE token/character.

        LaTeX semantics: without braces a command takes the next token only,
        and a bare numeric argument takes a single digit (\\frac12 == \\frac{1}{2}).
        """
        if self.peek()[0] == '{':
            return self.parse_group()
        t, v = self.peek()
        if t == 'chars' and v:
            first, rest = v[0], v[1:]
            if rest:
                self.toks[self.pos] = ('chars', rest)
            else:
                self.next()
            return _chars_node(first)
        if t in ('cmd', 'begin'):
            return self.parse_atom()
        if t in ('^', '_', '&', 'newline'):
            self.next()
            return empty()
        return empty()

    def consume_delim(self):
        """Consume one delimiter character, pushing the rest of the token back."""
        t, v = self.peek()
        if t == 'cmd':
            self.next()
            return '' if v == '.' else SYMBOLS.get(v, GREEK.get(v, v))
        if t == 'chars' and v:
            ch, rest = v[0], v[1:]
            if rest:
                self.toks[self.pos] = ('chars', rest)
            else:
                self.next()
            return '' if ch == '.' else ch
        return ''

    def parse_bracket_group(self):
        """Read an optional [ ... ] group where '[' lives inside a chars token."""
        t, v = self.peek()
        if t != 'chars' or not v.startswith('['):
            return None
        self.next()
        if v[1:]:
            self.toks.insert(self.pos, ('chars', v[1:]))
        buf = []
        while self.pos < len(self.toks):
            tt, vv = self.next()
            if tt == 'chars' and ']' in vv:
                i = vv.index(']')
                buf.append(vv[:i])
                if vv[i + 1:]:
                    self.toks.insert(self.pos, ('chars', vv[i + 1:]))
                break
            if tt == 'cmd':
                buf.append('\\' + str(vv))
            elif tt == 'chars':
                buf.append(vv)
            elif tt in ('^', '_', '{', '}'):
                buf.append(tt)
        return parse(''.join(buf)).node

    def plain_arg_text(self):
        """Read a braced group as literal text (for \\text{...})."""
        if self.peek()[0] != '{':
            a = self.parse_arg()
            return _node_text(a)
        self.next()
        depth, buf = 1, []
        while self.pos < len(self.toks) and depth:
            t, v = self.next()
            if t == '{':
                depth += 1
                buf.append('{')
            elif t == '}':
                depth -= 1
                if depth:
                    buf.append('}')
            elif t == 'cmd':
                buf.append(SYMBOLS.get(v, '\\' + str(v)))
            elif t == 'chars':
                buf.append(v)
            elif t == 'newline':
                buf.append(' ')
            elif t in ('^', '_', '&'):
                buf.append(t)
        return ''.join(buf)

    # -- sequence ---------------------------------------------------------
    def parse_sequence(self, stop=None):
        stop = stop or set()
        items = []
        while self.pos < len(self.toks):
            t, v = self.peek()
            if t in stop or (t == 'cmd' and v in stop):
                return seq(_merge_runs(items)), (t, v)
            if t == 'end' and 'end' not in stop:
                return seq(_merge_runs(items)), (t, v)
            if t == '}':
                if '}' in stop:
                    return seq(items), (t, v)
                self.next()
                continue
            if t in ('&', 'newline'):
                if t in stop:
                    return seq(items), (t, v)
                self.next()
                continue
            atom = self.parse_atom()
            if atom is None:
                continue
            # attach scripts
            sub = sup = None
            for _ in range(2):
                s, _ = self.peek()
                if s == '_':
                    self.next()
                    sub = self.parse_arg()
                elif s == '^':
                    self.next()
                    sup = self.parse_arg()
                else:
                    break
            if sub is not None or sup is not None:
                if atom.kind == 'nary':
                    atom.b, atom.c = sub or empty(), sup or empty()
                    items.append(atom)
                elif atom.kind == 'limfunc' and sub is not None:
                    base = run(atom.a, plain=True)
                    low = Node('limLow', base, sub)
                    items.append(Node('limUpp', low, sup) if sup is not None else low)
                elif atom.kind == 'opname':
                    items.append(Node('limLow', atom.a, sub) if sup is None
                                 else Node('limUpp', Node('limLow', atom.a, sub), sup))
                else:
                    if sub is not None and sup is not None:
                        items.append(Node('subsup', atom, sub, sup))
                    elif sub is not None:
                        items.append(Node('sub', atom, sub))
                    else:
                        items.append(Node('sup', atom, sup))
            else:
                items.append(atom)
        return seq(_merge_runs(items)), (None, None)

    # -- atoms ------------------------------------------------------------
    def parse_atom(self):
        t, v = self.next()
        if t is None:
            return None
        if t == 'chars':
            return _chars_node(v)
        if t == '{':
            self.pos -= 1
            return self.parse_group()
        if t in ('&', 'newline', '^', '_', '}', 'end'):
            return None
        if t == 'begin':
            return self.parse_environment(v)
        if t != 'cmd':
            return None
        name = v

        # ---- structural ----
        if name == 'frac' or name in ('dfrac', 'tfrac', 'cfrac', 'ifrac', 'binom', 'dbinom', 'tbinom'):
            num, den = self.parse_arg(), self.parse_arg()
            is_binom = 'binom' in name
            return Node('frac', num, den, meta={'binom': is_binom})
        if name == 'genfrac':
            for _ in range(4):
                self.parse_arg()
            return Node('frac', self.parse_arg(), self.parse_arg())
        if name == 'sqrt':
            deg = self.parse_bracket_group()
            if deg is not None:
                return Node('root', deg, self.parse_arg())
            return Node('rad', self.parse_arg())
        if name == 'text' or name in ('textrm', 'textnormal', 'textbf', 'textit',
                                      'textsf', 'texttt', 'mbox', 'hbox', 'operatorname',
                                      'mathrm', 'mathbf', 'mathit', 'mathsf', 'mathtt',
                                      'mathbb', 'Bbb', 'mathcal', 'mathscr', 'mathfrak',
                                      'boldsymbol', 'bm', 'emph'):
            key = 'mathbb' if name == 'Bbb' else name
            content = self.plain_arg_text()
            sty = STYLE_OMML.get(key, 'p')
            alpha = key if key in STYLE_ALPHA_BASE else None
            txt = ''.join(math_alpha(c, alpha) or c for c in content) if alpha else content
            return run(txt, plain=True, style=sty, nor=key in ('text', 'textrm', 'textnormal',
                                                               'textbf', 'textit', 'textsf',
                                                               'texttt', 'mbox', 'hbox', 'emph'))
        if name in ('overline', 'underline', 'overbrace', 'underbrace',
                    'overrightarrow', 'overleftarrow', 'overleftrightarrow',
                    'underrightarrow', 'underleftarrow', 'underleftrightarrow',
                    'overparen', 'underparen'):
            e = self.parse_arg()
            if name == 'overline':
                return Node('bar', e, 'top')
            if name == 'underline':
                return Node('bar', e, 'bot')
            if name in ('overbrace', 'underbrace', 'overparen', 'underparen'):
                return Node('groupchr', e, '⏞' if 'over' in name else '⏟',
                            'top' if 'over' in name else 'bot')
            return Node('acc', e, ACCENTS[name], meta={'stretch': True})
        if name in ACCENTS and name not in ('overbrace', 'underbrace'):
            return Node('acc', self.parse_arg(), ACCENTS[name])
        if name in ('overset', 'stackrel'):
            top = self.parse_arg()
            base = self.parse_arg()
            return Node('limUpp', base, top)
        if name == 'underset':
            bot = self.parse_arg()
            base = self.parse_arg()
            return Node('limLow', base, bot)
        if name == 'boxed' or name in ('fbox', 'framebox'):
            return Node('box', self.parse_arg())
        if name in ('cancel', 'bcancel', 'xcancel'):
            self.warn(f'Word/WPS 不支持 \\{name}，已降级为原样文本')
            return run('\\' + name, plain=True)
        if name in NARY:
            return Node('nary', NARY[name], empty(), empty(), empty())
        if name in LIM_FUNCS:
            return Node('limfunc', LIM_FUNCS[name])
        if name in FUNCS:
            return run(name if name != 'operatorname' else self.plain_arg_text(), plain=True)
        if name in ('limits', 'nolimits', 'displaystyle', 'textstyle',
                    'scriptstyle', 'scriptscriptstyle'):
            return None
        if name in ('left', 'right', 'middle'):
            return self.parse_delimited(name)
        if name in ('big', 'Big', 'bigg', 'Bigg', 'bigl', 'bigr',
                    'Bigl', 'Bigr', 'biggl', 'biggr', 'Biggl', 'Biggr',
                    'bigm', 'Bigm', 'biggm', 'Biggm'):
            ch = self.consume_delim()
            return run(ch, plain=True) if ch else None
        if name in ('xrightarrow', 'xleftarrow'):
            below = self.parse_bracket_group()
            above = self.parse_arg()
            arrow = run('⟶' if name == 'xrightarrow' else '⟵', plain=True)
            node = Node('limUpp', arrow, above)
            if below:
                node = Node('limLow', node, below)
            return node
        if name in ('ce', 'cf'):
            return self.parse_chemistry()
        if name in ('bra', 'ket'):
            e = self.parse_arg()
            if name == 'bra':
                return seq([run('⟨', plain=True), e, run('|', plain=True)])
            return seq([run('|', plain=True), e, run('⟩', plain=True)])
        if name in ('tag', 'label', 'notag', 'ref', 'eqref', 'nonumber'):
            self.parse_arg() if name in ('tag', 'label', 'ref', 'eqref') else None
            self.warn(f'Word/WPS 会静默丢弃 \\{name}')
            return None
        if name == 'color' or name == 'textcolor':
            self.parse_arg()
            return self.parse_arg() if name == 'textcolor' else None
        if name in ('hspace', 'mkern', 'mskip'):
            self.parse_arg()
            return run('\u2003', plain=True)
        if name == 'not':
            a = self.parse_arg()
            txt = _node_text(a)
            neg = {'=': '≠', '<': '≮', '>': '≯', '≤': '≰', '≥': '≱',
                   '∈': '∉', '⊂': '⊄', '⊆': '⊈', '∼': '≁', '≡': '≢'}
            return run(neg.get(txt, txt + '\u0338'), plain=True)
        if name in ('newcommand', 'renewcommand', 'def'):
            self.warn(f'Word/WPS 对 \\{name} 宏支持有限，建议展开为等价表达式')
            return None
        if name in ('displaystyle', 'allowdisplaybreaks'):
            return None

        # ---- symbol lookup ----
        if name in GREEK:
            return run(GREEK[name], plain=True)
        if name in SYMBOLS:
            return run(SYMBOLS[name], plain=True)
        if name in ('cr', 'newline'):
            return None
        if name == '&':
            return run('&', plain=True)
        # unknown command: keep as literal text, mirroring Word's behaviour
        self.warn(f'未知命令 \\{name}：Word/WPS 会显示为字面文本，请改写为等价写法')
        return run('\\' + name, plain=True)

    def parse_delimited(self, which):
        beg = self.consume_delim()
        if which in ('right', 'middle'):
            return run(beg, plain=True) if beg else None
        body, _ = self.parse_sequence(stop={'right'})
        end = ''
        if self.peek() == ('cmd', 'right'):
            self.next()
            end = self.consume_delim()
        return Node('delim', body, beg, end)

    def parse_environment(self, env):
        if env in ('matrix', 'pmatrix', 'bmatrix', 'Bmatrix', 'vmatrix',
                   'Vmatrix', 'smallmatrix', 'array', 'cases', 'rcases',
                   'aligned', 'align', 'align*', 'gathered', 'eqalign',
                   'split', 'subarray'):
            delims = {
                'pmatrix': ('(', ')'), 'bmatrix': ('[', ']'),
                'Bmatrix': ('{', '}'), 'vmatrix': ('|', '|'),
                'Vmatrix': ('‖', '‖'), 'cases': ('{', ''),
                'rcases': ('', '}'),
            }.get(env, ('', ''))
            self.parse_arg() if env in ('array', 'subarray') else None
            rows, row, cells = [], [], []
            while self.pos < len(self.toks):
                t, v = self.peek()
                if t == 'end':
                    self.next()
                    break
                if t == 'newline':
                    self.next()
                    cells.append(seq(row))
                    rows.append(cells)
                    row, cells = [], []
                    continue
                if t == '&':
                    self.next()
                    cells.append(seq(row))
                    row = []
                    continue
                a = self.parse_atom()
                if a is None:
                    continue
                s, _ = self.peek()
                if s in ('^', '_'):
                    sub = sup = None
                    for _ in range(2):
                        s2, _ = self.peek()
                        if s2 == '_':
                            self.next(); sub = self.parse_arg()
                        elif s2 == '^':
                            self.next(); sup = self.parse_arg()
                        else:
                            break
                    if sub is not None and sup is not None:
                        a = Node('subsup', a, sub, sup)
                    elif sub is not None:
                        a = Node('sub', a, sub)
                    elif sup is not None:
                        a = Node('sup', a, sup)
                row.append(a)
            if row or cells:
                cells.append(seq(row))
                rows.append(cells)
            if not rows:
                return empty()
            if env in ('aligned', 'align', 'align*', 'gathered', 'eqalign', 'split'):
                node = Node('eqarr', rows)
            else:
                node = Node('matrix', rows)
            if delims[0] or delims[1]:
                node = Node('delim', node, delims[0], delims[1])
            return node
        # generic environment: parse content until \end
        body, _ = self.parse_sequence(stop=set())
        if self.peek()[0] == 'end':
            self.next()
        self.warn(f'环境 {env} 可能不被 Word/WPS 支持，已按普通内容处理')
        return body

    def parse_chemistry(self):
        """Minimal mhchem support: \\ce{H2O}, \\ce{2H2 + O2 -> 2H2O}."""
        if self.peek()[0] != '{':
            return run('', plain=True)
        raw = self.plain_arg_text()
        out = []
        i = 0
        while i < len(raw):
            c = raw[i]
            if c == '-' and raw[i:i + 2] == '->':
                out.append(run('→', plain=True)); i += 2; continue
            if c.isdigit() and out and out[-1].kind == 'run':
                out.append(Node('sub', out.pop(), run(c, plain=True)))
                i += 1; continue
            if c == '^' and i + 1 < len(raw):
                out.append(Node('sup', out.pop() if out else empty(),
                                run(raw[i + 1], plain=True)))
                i += 2; continue
            if c == '_' and i + 1 < len(raw):
                out.append(Node('sub', out.pop() if out else empty(),
                                run(raw[i + 1], plain=True)))
                i += 2; continue
            if c in ' \t':
                out.append(run(' ', plain=True))
            else:
                out.append(run(c, plain=True))
            i += 1
        return seq(out)


def _delim_text(tok):
    t, v = tok
    if t == 'cmd':
        return SYMBOLS.get(v, GREEK.get(v, v))
    return v[0] if v else ''


def _delim_run(tok):
    return run(_delim_text(tok), plain=True)


def _merge_runs(items):
    """Coalesce adjacent identical-style runs AFTER scripts have been attached."""
    out = []
    for x in items:
        if (out and x.kind == 'run' and out[-1].kind == 'run'
                and x.meta == out[-1].meta):
            out[-1].a = (out[-1].a or '') + (x.a or '')
        else:
            out.append(x)
    return out


def _chars_node(s):
    """Split a plain-char run into italic letters and upright numbers/operators."""
    items, buf, plain = [], [], None
    for ch in s:
        p = bool(UPRIGHT_RE.match(ch))
        if plain is not None and p != plain:
            items.append(run(''.join(buf), plain=plain))
            buf = []
        plain = p
        buf.append(ch)
    if buf:
        items.append(run(''.join(buf), plain=plain))
    return items[0] if len(items) == 1 else seq(items)


def _node_text(n):
    if n is None:
        return ''
    if n.kind == 'run':
        return n.a or ''
    if n.kind == 'seq':
        return ''.join(_node_text(x) for x in n.a)
    if n.kind in ('sub', 'sup'):
        return _node_text(n.a)
    return ''


def parse(latex: str) -> ParseResult:
    # Expand multi-char tokens into single characters so that an unbraced
    # script argument consumes exactly one token (LaTeX semantics).
    toks = []
    for t, v in tokenize(latex):
        if t == 'chars' and v and len(v) > 1:
            toks.extend(('chars', ch) for ch in v)
        else:
            toks.append((t, v))
    p = Parser(toks)
    node, _ = p.parse_sequence()
    return ParseResult(node, p.warnings)


# --------------------------------------------------------------------------- #
# OMML renderer
# --------------------------------------------------------------------------- #
def _r(text, plain=False, style=None, nor=False):
    pr = ''
    bits = []
    if style and style != 'i':
        bits.append(f'<m:sty m:val="{xe(style)}"/>')
    elif plain:
        bits.append('<m:sty m:val="p"/>')
    if nor:
        bits.append('<m:nor/>')
    if bits:
        pr = '<m:rPr>' + ''.join(bits) + '</m:rPr>'
    return f'<m:r>{pr}<m:t>{xe(text)}</m:t></m:r>'


def omml(n: Node) -> str:
    k = n.kind
    if k == 'seq':
        return ''.join(omml(x) for x in n.a)
    if k == 'run':
        return _r(n.a or '', n.meta.get('plain', False), n.meta.get('style'),
                  n.meta.get('nor', False))
    if k == 'frac':
        typ = 'noBar' if n.meta.get('binom') else 'bar'
        dpr = '<m:fPr><m:type m:val="%s"/></m:fPr>' % typ
        inner = f'<m:num>{omml(n.a)}</m:num><m:den>{omml(n.b)}</m:den>'
        out = f'<m:f>{dpr}{inner}</m:f>'
        if n.meta.get('binom'):
            out = _delim(out, '(', ')')
        return out
    if k == 'rad':
        return ('<m:rad><m:radPr><m:degHide m:val="1"/></m:radPr>'
                f'<m:deg/><m:e>{omml(n.a)}</m:e></m:rad>')
    if k == 'root':
        return (f'<m:rad><m:radPr><m:degHide m:val="0"/></m:radPr>'
                f'<m:deg>{omml(n.a)}</m:deg><m:e>{omml(n.b)}</m:e></m:rad>')
    if k == 'sub':
        return f'<m:sSub><m:e>{omml(n.a)}</m:e><m:sub>{omml(n.b)}</m:sub></m:sSub>'
    if k == 'sup':
        return f'<m:sSup><m:e>{omml(n.a)}</m:e><m:sup>{omml(n.b)}</m:sup></m:sSup>'
    if k == 'subsup':
        return (f'<m:sSubSup><m:e>{omml(n.a)}</m:e><m:sub>{omml(n.b)}</m:sub>'
                f'<m:sup>{omml(n.c)}</m:sup></m:sSubSup>')
    if k == 'pre':
        return (f'<m:sPre><m:sPrePr/><m:sub>{omml(n.b)}</m:sub>'
                f'<m:sup>{omml(n.c)}</m:sup><m:e>{omml(n.a)}</m:e></m:sPre>')
    if k == 'nary':
        chr_v = n.a or '∑'
        limloc = n.meta.get('limloc', 'undOvr')
        pr = (f'<m:naryPr><m:chr m:val="{xe(chr_v)}"/>'
              f'<m:limLoc m:val="{limloc}"/></m:naryPr>')
        return (f'<m:nary>{pr}<m:sub>{omml(n.b)}</m:sub>'
                f'<m:sup>{omml(n.c)}</m:sup><m:e>{omml(n.d)}</m:e></m:nary>')
    if k == 'delim':
        return _delim(omml(n.a), n.b or '', n.c or '')
    if k == 'acc':
        return (f'<m:acc><m:accPr><m:chr m:val="{xe(n.b)}"/></m:accPr>'
                f'<m:e>{omml(n.a)}</m:e></m:acc>')
    if k == 'bar':
        pos = 'top' if n.b == 'top' else 'bot'
        return (f'<m:bar><m:barPr><m:pos m:val="{pos}"/></m:barPr>'
                f'<m:e>{omml(n.a)}</m:e></m:bar>')
    if k == 'groupchr':
        pos = 'top' if n.c == 'top' else 'bot'
        return (f'<m:groupChr><m:groupChrPr><m:chr m:val="{xe(n.b)}"/>'
                f'<m:pos m:val="{pos}"/><m:vertJc m:val="{pos}"/>'
                f'</m:groupChrPr><m:e>{omml(n.a)}</m:e></m:groupChr>')
    if k == 'limLow':
        return (f'<m:limLow><m:limLowPr/><m:e>{omml(n.a)}</m:e>'
                f'<m:lim>{omml(n.b)}</m:lim></m:limLow>')
    if k == 'limUpp':
        return (f'<m:limUpp><m:limUppPr/><m:e>{omml(n.a)}</m:e>'
                f'<m:lim>{omml(n.b)}</m:lim></m:limUpp>')
    if k == 'matrix':
        rows = n.a or []
        ncols = max((len(r) for r in rows), default=1)
        mcs = (f'<m:mcs><m:mc><m:mcPr><m:count m:val="{ncols}"/>'
               '<m:mcJc m:val="center"/></m:mcPr></m:mc></m:mcs>')
        mpr = f'<m:mPr><m:baseJc m:val="center"/>{mcs}</m:mPr>'
        body = ''.join('<m:mr>' + ''.join(f'<m:e>{omml(c)}</m:e>' for c in r)
                       + '</m:mr>' for r in rows)
        return f'<m:m>{mpr}{body}</m:m>'
    if k == 'eqarr':
        body = ''.join(f'<m:e>{omml(seq(r))}</m:e>' for r in (n.a or []))
        return f'<m:eqArr><m:eqArrPr><m:baseJc m:val="center"/></m:eqArrPr>{body}</m:eqArr>'
    if k == 'box':
        return f'<m:borderBox><m:borderBoxPr/><m:e>{omml(n.a)}</m:e></m:borderBox>'
    return ''


def _delim(inner, beg, end):
    dpr = '<m:dPr>'
    if beg:
        dpr += f'<m:begChr m:val="{xe(beg)}"/>'
    if end:
        dpr += f'<m:endChr m:val="{xe(end)}"/>'
    dpr += '<m:grow m:val="1"/></m:dPr>'
    return f'<m:d>{dpr}<m:e>{inner}</m:e></m:d>'


def latex_to_omml(latex: str, display: bool = False):
    r = parse(latex)
    body = omml(r.node)
    if display:
        xml = ('<m:oMathPara><m:oMathParaPr><m:jc m:val="center"/></m:oMathParaPr>'
               f'<m:oMath>{body}</m:oMath></m:oMathPara>')
    else:
        xml = f'<m:oMath>{body}</m:oMath>'
    return xml, r.warnings


# --------------------------------------------------------------------------- #
# MathML renderer (for CF_HTML clipboard)
# --------------------------------------------------------------------------- #
def _mrow(items):
    s = ''.join(items)
    return s if len(items) == 1 else f'<mrow>{s}</mrow>'


def mathml(n: Node) -> str:
    k = n.kind
    if k == 'seq':
        return ''.join(mathml(x) for x in n.a)
    if k == 'run':
        txt = xe(n.a or '')
        variant = ''
        if n.meta.get('style') == 'b':
            variant = ' mathvariant="bold"'
        elif n.meta.get('plain') or n.meta.get('nor'):
            variant = ' mathvariant="normal"'
        # choose mi (identifier) / mn (number) / mo (operator) / mtext
        raw = n.a or ''
        if n.meta.get('nor'):
            tag = 'mtext'
        elif raw and raw[0].isdigit():
            tag = 'mn'
        elif raw and all(c in '+-=<>()[]{},.;:!?/|' for c in raw):
            tag = 'mo'
        elif raw and not any(c.isalnum() for c in raw):
            tag = 'mo'
        else:
            tag = 'mi'
        return f'<{tag}{variant}>{txt}</{tag}>'
    if k == 'frac':
        a, b = mathml(n.a), mathml(n.b)
        if n.meta.get('binom'):
            return f'<mo>(</mo><mfrac linethickness="0"><mrow>{a}</mrow><mrow>{b}</mrow></mfrac><mo>)</mo>'
        return f'<mfrac><mrow>{a}</mrow><mrow>{b}</mrow></mfrac>'
    if k == 'rad':
        return f'<msqrt><mrow>{mathml(n.a)}</mrow></msqrt>'
    if k == 'root':
        return f'<mroot><mrow>{mathml(n.b)}</mrow><mrow>{mathml(n.a)}</mrow></mroot>'
    if k == 'sub':
        return f'<msub><mrow>{mathml(n.a)}</mrow><mrow>{mathml(n.b)}</mrow></msub>'
    if k == 'sup':
        return f'<msup><mrow>{mathml(n.a)}</mrow><mrow>{mathml(n.b)}</mrow></msup>'
    if k == 'subsup':
        return (f'<msubsup><mrow>{mathml(n.a)}</mrow><mrow>{mathml(n.b)}</mrow>'
                f'<mrow>{mathml(n.c)}</mrow></msubsup>')
    if k == 'nary':
        op = f'<mo movablelimits="false">{xe(n.a or "∑")}</mo>'
        sub, sup = mathml(n.b), mathml(n.c)
        if sub or sup:
            if sup and sub:
                base = f'<munderover>{op}<mrow>{sub}</mrow><mrow>{sup}</mrow></munderover>'
            elif sub:
                base = f'<munder>{op}<mrow>{sub}</mrow></munder>'
            else:
                base = f'<mover>{op}<mrow>{sup}</mrow></mover>'
        else:
            base = op
        e = mathml(n.d)
        return base + (f'<mrow>{e}</mrow>' if e else '')
    if k == 'delim':
        return (f'<mrow>' + (f'<mo>{xe(n.b)}</mo>' if n.b else '')
                + mathml(n.a) + (f'<mo>{xe(n.c)}</mo>' if n.c else '') + '</mrow>')
    if k == 'acc':
        return f'<mover accent="true"><mrow>{mathml(n.a)}</mrow><mo>{xe(n.b)}</mo></mover>'
    if k == 'bar':
        if n.b == 'top':
            return f'<mover accent="true"><mrow>{mathml(n.a)}</mrow><mo>¯</mo></mover>'
        return f'<munder accentunder="true"><mrow>{mathml(n.a)}</mrow><mo>¯</mo></munder>'
    if k == 'groupchr':
        if n.c == 'top':
            return f'<mover accent="true"><mrow>{mathml(n.a)}</mrow><mo>{xe(n.b)}</mo></mover>'
        return f'<munder accentunder="true"><mrow>{mathml(n.a)}</mrow><mo>{xe(n.b)}</mo></munder>'
    if k == 'limLow':
        return f'<munder><mrow>{mathml(n.a)}</mrow><mrow>{mathml(n.b)}</mrow></munder>'
    if k == 'limUpp':
        return f'<mover><mrow>{mathml(n.a)}</mrow><mrow>{mathml(n.b)}</mrow></mover>'
    if k == 'matrix':
        rows = ''.join('<mtr>' + ''.join(f'<mtd><mrow>{mathml(c)}</mrow></mtd>' for c in r)
                       + '</mtr>' for r in (n.a or []))
        return f'<mtable>{rows}</mtable>'
    if k == 'eqarr':
        rows = ''.join(f'<mtr><mtd><mrow>{mathml(seq(r))}</mrow></mtd></mtr>'
                       for r in (n.a or []))
        return f'<mtable>{rows}</mtable>'
    if k == 'box':
        return f'<menclose notation="box"><mrow>{mathml(n.a)}</mrow></menclose>'
    return ''


def latex_to_mathml(latex: str, display: bool = False):
    r = parse(latex)
    body = mathml(r.node)
    disp = ' display="block"' if display else ''
    return f'<math xmlns="{MATHML_NS}"{disp}><mrow>{body}</mrow></math>', r.warnings


# --------------------------------------------------------------------------- #
if __name__ == '__main__':
    ap = argparse.ArgumentParser(description='LaTeX -> OMML / MathML (zero deps)')
    ap.add_argument('latex', nargs='?', default='')
    ap.add_argument('--omml', action='store_true')
    ap.add_argument('--mathml', action='store_true')
    ap.add_argument('--ast', action='store_true')
    ap.add_argument('--display', action='store_true')
    args = ap.parse_args()
    src = args.latex or sys.stdin.read()
    if args.ast:
        res = parse(src)
        print(json.dumps({'node': res.node, 'warnings': res.warnings},
                         default=lambda o: o.__dict__, ensure_ascii=False, indent=2))
    elif args.mathml:
        xml, w = latex_to_mathml(src, args.display)
        print(xml)
        for x in w:
            print('WARN: ' + x, file=sys.stderr)
    else:
        xml, w = latex_to_omml(src, args.display)
        print(xml)
        for x in w:
            print('WARN: ' + x, file=sys.stderr)

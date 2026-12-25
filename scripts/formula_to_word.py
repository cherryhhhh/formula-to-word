#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""formula-to-word: turn a formula into something that pastes into Word/WPS unchanged.

Three delivery channels (choose by target app):
  1. --pasteable : $...$ / \\[...\\] LaTeX text. Auto-imports in Microsoft 365
                   (Windows 2606+ / Mac 16.110+).
  2. --clipboard : CF_HTML + MathML + Unicode text. Ctrl+V into Word gives a
                   native editable equation (Windows only).
  3. --docx PATH : .docx with native OMML equations. Works in WPS and every
                   Word version; open and copy the equation into the target doc.

Examples:
  python formula_to_word.py --latex '\\frac{1}{2}' --pasteable
  python formula_to_word.py --latex '\\sum_{i=1}^n i' --clipboard
  python formula_to_word.py --latex 'x^2+y^2=z^2' --docx out.docx
  python formula_to_word.py --file answer.md --docx out.docx --clipboard
  python formula_to_word.py --latex '\\cancel{x}' --check
"""
from __future__ import annotations

import argparse
import json
import os
import re
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from latex2omml import latex_to_omml, latex_to_mathml, parse  # noqa: E402
import make_docx  # noqa: E402

# Commands Word/WPS explicitly do not support (become literal text or are dropped)
UNSUPPORTED = {
    'smash', 'ensuremath', 'mathnormal', 'mathord', 'mathbin', 'mathopen',
    'mathclose', 'mathpunct', 'mathinner', 'strut', 'mathstrut', 'rule',
    'raisebox', 'above', 'overwithdelims', 'atopwithdelims',
    'abovewithdelims', 'let', 'providecommand', 'edef',
    'DeclareMathOperator', 'sideset', 'intertext', 'shortintertext',
    'shoveleft', 'shoveright', 'hdotsfor', 'xleftrightarrow',
    'xhookleftarrow', 'xhookrightarrow', 'xmapsto', 'nobreakdash',
    'allowdisplaybreaks', 'displaybreak', 'numberwithin', 'raisetag',
    'sout', 'uline', 'uuline', 'underbracket', 'overbracket', 'prescript',
    'coloneqq', 'eqqcolon', 'dv', 'pdv', 'braket', 'SI', 'tensor',
    'cancel', 'bcancel', 'xcancel',
}
# Parsed but silently dropped / lossy in Word
LOSSY = {
    'tag': '公式编号会被静默丢弃',
    'label': '标签会被静默丢弃',
    'notag': '会被静默丢弃',
    'nonumber': '会被静默丢弃',
    'ref': '交叉引用会被丢弃',
    'eqref': '交叉引用会被丢弃',
    'dfrac': '与 \\frac 等价，显示样式差异丢失',
    'tfrac': '与 \\frac 等价，文本样式差异丢失',
    'cfrac': '连续分数对齐信息丢失',
    'dbinom': '与 \\binom 等价',
    'tbinom': '与 \\binom 等价',
    'displaystyle': '不影响 OMML 输出',
    'textstyle': '不影响 OMML 输出',
    'color': '颜色在导出回 LaTeX 时丢失',
    'textcolor': '颜色在导出回 LaTeX 时丢失',
}

# Unicode math -> LaTeX, for users pasting "linear" / Unicode formulas
UNICODE_MAP = {
    '×': r'\times ', '÷': r'\div ', '±': r'\pm ', '∓': r'\mp ',
    '·': r'\cdot ', '≤': r'\leq ', '≥': r'\geq ', '≠': r'\neq ',
    '≈': r'\approx ', '≡': r'\equiv ', '∼': r'\sim ', '∝': r'\propto ',
    '∈': r'\in ', '∉': r'\notin ', '⊂': r'\subset ', '⊃': r'\supset ',
    '⊆': r'\subseteq ', '⊇': r'\supseteq ', '∪': r'\cup ', '∩': r'\cap ',
    '∞': r'\infty ', '∂': r'\partial ', '∇': r'\nabla ', '∑': r'\sum ',
    '∏': r'\prod ', '∫': r'\int ', '√': r'\sqrt', '→': r'\to ',
    '←': r'\leftarrow ', '⇒': r'\Rightarrow ', '⇔': r'\Leftrightarrow ',
    '∀': r'\forall ', '∃': r'\exists ', '∅': r'\emptyset ',
    'α': r'\alpha ', 'β': r'\beta ', 'γ': r'\gamma ', 'δ': r'\delta ',
    'ε': r'\epsilon ', 'θ': r'\theta ', 'λ': r'\lambda ', 'μ': r'\mu ',
    'π': r'\pi ', 'ρ': r'\rho ', 'σ': r'\sigma ', 'τ': r'\tau ',
    'φ': r'\phi ', 'ψ': r'\psi ', 'ω': r'\omega ', 'Δ': r'\Delta ',
    'Γ': r'\Gamma ', 'Ω': r'\Omega ', 'Σ': r'\Sigma ', 'Λ': r'\Lambda ',
    'Φ': r'\Phi ', 'Π': r'\Pi ', 'Θ': r'\Theta ', 'Ξ': r'\Xi ',
    '⋯': r'\cdots ', '…': r'\ldots ', '‖': r'\Vert ', '⟨': r'\langle ',
    '⟩': r'\rangle ', '∘': r'\circ ', '⊕': r'\oplus ', '⊗': r'\otimes ',
    '⊥': r'\perp ', '∥': r'\parallel ', '∧': r'\wedge ', '∨': r'\vee ',
    '′': r'\prime ', '∴': r'\therefore ', '∵': r'\because ',
    '≪': r'\ll ', '≫': r'\gg ', '∠': r'\angle ',
}
SUPERSCRIPTS = {'⁰': '0', '¹': '1', '²': '2', '³': '3', '⁴': '4', '⁵': '5',
                '⁶': '6', '⁷': '7', '⁸': '8', '⁹': '9', 'ⁿ': 'n', '⁺': '+',
                '⁻': '-'}
SUBSCRIPTS = {'₀': '0', '₁': '1', '₂': '2', '₃': '3', '₄': '4', '₅': '5',
              '₆': '6', '₇': '7', '₈': '8', '₉': '9', 'ₙ': 'n', 'ᵢ': 'i',
              '₌': '=', '₊': '+', '₋': '-', 'ⱼ': 'j', 'ₓ': 'x'}


def unwrap(latex: str):
    """Strip math delimiters / environments. Returns (latex, display)."""
    s = latex.strip()
    display = False
    pairs = [(r'\[', r'\]'), ('$$', '$$'), (r'\(', r'\)'), ('$', '$')]
    for a, b in pairs:
        if s.startswith(a) and s.endswith(b) and len(s) > len(a) + len(b) - 1:
            display = a in (r'\[', '$$')
            return s[len(a):-len(b)].strip(), display
    m = re.match(r'^\\begin\{(equation\*?|align\*?|gather\*?|multline\*?)\}(.*)\\end\{\1\}$',
                 s, re.S)
    if m:
        return m.group(2).strip(), True
    if '\n' in s or '\\\\' in s:
        display = True
    return s, display


def normalize_unicode(s: str) -> str:
    """Convert a pasted Unicode/linear formula into LaTeX (best effort)."""
    if '\\' in s:
        return s
    out = []
    for ch in s:
        if ch in SUPERSCRIPTS:
            out.append('^{' + SUPERSCRIPTS[ch] + '}')
        elif ch in SUBSCRIPTS:
            out.append('_{' + SUBSCRIPTS[ch] + '}')
        elif ch in UNICODE_MAP:
            out.append(UNICODE_MAP[ch])
        else:
            out.append(ch)
    t = ''.join(out).strip()
    # merge consecutive sub/superscript runs: _{i}_{=}_{1} -> _{i=1}
    for _ in range(12):
        prev = t
        t = re.sub(r'_\{([^{}]*)\}_\{([^{}]*)\}', r'_{\1\2}', t)
        t = re.sub(r'\^\{([^{}]*)\}\^\{([^{}]*)\}', r'^{\1\2}', t)
        if t == prev:
            break
    # √(...)  ->  \sqrt{...}
    t = re.sub(r'\\sqrt\s*\(([^()]*)\)', r'\\sqrt{\1}', t)
    # ( numerator ) / ( denominator ) -> \frac{...}{...}
    t = re.sub(r'\(([^()]+)\)\s*/\s*\(([^()]+)\)', r'\\frac{\1}{\2}', t)
    return t


def check_compat(latex: str) -> dict:
    r = parse(latex)
    issues = []
    for w in r.warnings:
        issues.append({'level': 'warn', 'message': w})
    for name in re.findall(r'\\([A-Za-z]+)', latex):
        if name in UNSUPPORTED:
            issues.append({'level': 'error',
                           'message': '\\%s 不被 Word/WPS 支持，会显示为字面文本；请改写' % name})
        elif name in LOSSY:
            issues.append({'level': 'info', 'message': '\\%s：%s' % (name, LOSSY[name])})
    if latex.count('{') != latex.count('}'):
        issues.append({'level': 'error', 'message': '花括号不配对'})
    if latex.count(r'\left') != latex.count(r'\right'):
        issues.append({'level': 'error', 'message': r'\left / \right 不配对'})
    # de-duplicate
    seen, uniq = set(), []
    for i in issues:
        if i['message'] not in seen:
            seen.add(i['message'])
            uniq.append(i)
    level = ('error' if any(i['level'] == 'error' for i in uniq)
             else 'warn' if uniq else 'ok')
    return {'status': level, 'issues': uniq, 'latex': latex,
            'omml_elements': len(parse(latex).node.a) if parse(latex).node.kind == 'seq' else 1}


# --------------------------------------------------------------------------- #
# Mixed text (Markdown / AI answer) -> docx blocks
# --------------------------------------------------------------------------- #
FORMULA_RE = re.compile(r'(\$\$[\s\S]+?\$\$|\\\[[\s\S]+?\\\]|\$[^$\n]+?\$|\\\([^)]+?\\\))')


def blocks_from_text(text: str, warnings: list):
    """Split text into ('display', omml)|('para', [('text'|'math', xml)])."""
    blocks = []
    # normalize CRLF, strip fenced code markers, keep paragraph structure
    text = text.replace('\r\n', '\n')
    paragraphs = re.split(r'\n\s*\n', text)
    for para in paragraphs:
        para = para.strip()
        if not para:
            continue
        # A whole paragraph that is one display formula
        whole = FORMULA_RE.fullmatch(para)
        if whole:
            latex, _ = unwrap(para)
            o, w = latex_to_omml(latex, display=True)
            warnings.extend(w)
            blocks.append(('display', o))
            continue
        segs = []
        pos = 0
        for m in FORMULA_RE.finditer(para):
            if m.start() > pos:
                segs.append(('text', para[pos:m.start()]))
            latex, disp = unwrap(m.group(0))
            o, w = latex_to_omml(latex, display=False)
            warnings.extend(w)
            segs.append(('math', o))
            pos = m.end()
        if pos < len(para):
            segs.append(('text', para[pos:]))
        if segs:
            blocks.append(('para', segs))
    return blocks


def blocks_from_latex(latex: str, display: bool, warnings: list):
    o, w = latex_to_omml(latex, display=display)
    warnings.extend(w)
    if display:
        return [('display', o)]
    return [('para', [('math', o)])]


# --------------------------------------------------------------------------- #
def main():
    ap = argparse.ArgumentParser(
        description='把数学公式转换成 Word/WPS 可直接粘贴、无需修改的格式')
    ap.add_argument('input', nargs='?', help='公式或文本（省略时读 stdin / --latex / --file）')
    ap.add_argument('--latex', help='单个 LaTeX 公式')
    ap.add_argument('--file', help='含 Markdown/LaTeX 公式的文本文件')
    ap.add_argument('--display', action='store_true', help='独立成行的显示公式')
    ap.add_argument('--pasteable', action='store_true', help='输出带 $...$ / \\[...\\] 的可粘贴 LaTeX')
    ap.add_argument('--clipboard', action='store_true', help='写入 Windows 剪贴板（Word 原生公式）')
    ap.add_argument('--docx', metavar='PATH', help='生成含 OMML 原生公式的 .docx')
    ap.add_argument('--check', action='store_true', help='只做 Word/WPS 兼容性检查')
    ap.add_argument('--json', action='store_true', help='JSON 结构化输出')
    ap.add_argument('--no-unicode-fix', action='store_true', help='跳过 Unicode/线性格式归一化')
    a = ap.parse_args()

    if a.file:
        with open(a.file, 'r', encoding='utf-8') as f:
            raw = f.read()
        mixed = True
    else:
        raw = a.latex or a.input or (sys.stdin.read() if not sys.stdin.isatty() else '')
        mixed = False
    if not raw.strip():
        ap.error('没有输入。用 --latex / --file 或位置参数提供公式。')

    warnings, result, auto_display = [], {}, False

    if mixed:
        latex_for_text = None
        blocks = blocks_from_text(raw, warnings)
    else:
        latex, auto_display = unwrap(raw)
        if not a.no_unicode_fix:
            fixed = normalize_unicode(latex)
            if fixed != latex:
                result['normalized_from'] = latex
                latex = fixed
        display = a.display or auto_display
        latex_for_text = latex
        blocks = blocks_from_latex(latex, display, warnings)

    # Delimited LaTeX for Microsoft 365 direct paste / plain-text clipboard
    if latex_for_text is not None:
        delim = ('\\[' + latex_for_text + '\\]') if a.display or unwrap(raw)[1] else \
                ('$' + latex_for_text + '$')
        result['pasteable_latex'] = delim
    result['display'] = bool(a.display or auto_display)
    result['warnings'] = list(dict.fromkeys(warnings))

    if a.check or not (a.pasteable or a.clipboard or a.docx):
        result['compat'] = check_compat(latex_for_text or raw)
        result['routes'] = {
            'microsoft365_new': '复制 pasteable_latex 直接 Ctrl+V（Windows 2606+ / Mac 16.110+）',
            'word_windows': '用 --clipboard 后 Ctrl+V，得到可编辑 Word 原生公式',
            'wps_or_old_word': '用 --docx 生成文档，打开后复制公式到目标文档',
        }

    if a.pasteable and 'pasteable_latex' in result:
        result['action'] = 'pasteable'
        if not a.json:
            print(result['pasteable_latex'])
    if a.clipboard:
        if latex_for_text is None:
            ap.error('--clipboard 只支持单公式输入（混排文本请用 --docx）')
        try:
            import clipboard_win
            mml, w = latex_to_mathml(latex_for_text, a.display or unwrap(raw)[1])
            warnings.extend(w)
            result['clipboard'] = clipboard_win.set_equation(
                mml, result.get('pasteable_latex', latex_for_text))
        except Exception as e:
            result['clipboard_error'] = str(e)
    if a.docx:
        path = make_docx.write_docx(a.docx, blocks)
        result['docx'] = {'path': path, **make_docx.verify_docx(path)}

    if a.json:
        print(json.dumps(result, ensure_ascii=False, indent=2))
    else:
        if a.pasteable and 'pasteable_latex' in result:
            pass  # already printed raw text above
        else:
            print(json.dumps(result, ensure_ascii=False, indent=2))
        if a.clipboard and 'clipboard' in result:
            print('已写入剪贴板，切到 Word 按 Ctrl+V 即为可编辑公式。')
        if a.docx and 'docx' in result:
            print('已生成 %s（%d 个原生公式），WPS/Word 打开即可编辑或复制。'
                  % (result['docx']['path'], result['docx']['oMath_count']))
    return 0


if __name__ == '__main__':
    sys.exit(main())

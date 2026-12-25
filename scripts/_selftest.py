#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Quick regression checks for latex2omml (run from this directory)."""
import sys
import xml.etree.ElementTree as ET
from latex2omml import latex_to_omml, latex_to_mathml, M_NS, MATHML_NS

CASES = [
    r'x^2+y^2=z^2',
    r'\frac{-b\pm\sqrt{b^2-4ac}}{2a}',
    r'\sum_{i=1}^{n} i = \frac{n(n+1)}{2}',
    r'\int_0^1 x^2\,dx',
    r'\begin{pmatrix}a & b\\ c & d\end{pmatrix}',
    r'\lim_{x \to 0}\frac{\sin x}{x}=1',
    r'\sqrt[3]{x^2+1}',
    r'\left(\frac{a}{b}\right)^2',
    r'\alpha+\beta\leq\gamma',
    r'\vec{v}\cdot\hat{n} = \overline{AB}',
    r'\begin{cases} x^2 & x\geq 0 \\ -x^2 & x<0 \end{cases}',
    r'\mathbb{R}^n \subseteq \mathcal{L}^2',
    r'e^{i\pi}+1=0',
    r'\ce{2H2 + O2 -> 2H2O}',
    r'\prod_{k=1}^{\infty}\left(1+\frac{1}{k^2}\right)',
    r'A=\begin{bmatrix}1&2\\3&4\end{bmatrix}',
    r'\overbrace{a+b+\cdots+z}^{26}',
    r'\text{当 } x\to\infty \text{ 时}',
]

def main():
    bad = 0
    for c in CASES:
        o, w1 = latex_to_omml(c)
        m, w2 = latex_to_mathml(c)
        try:
            ET.fromstring('<root xmlns:m="%s">%s</root>' % (M_NS, o))
            ET.fromstring(m)
            status = 'OK'
        except Exception as e:
            status, bad = 'FAIL ' + str(e), bad + 1
        warnings = w1 or w2
        print('%-4s %-55s omml=%4d mathml=%4d %s' %
              (status, c[:55], len(o), len(m), ('; '.join(warnings))[:90]))
        if status != 'OK':
            print('   OMML:', o[:400])
    print('\n%d/%d passed' % (len(CASES) - bad, len(CASES)))
    return 1 if bad else 0

if __name__ == '__main__':
    sys.exit(main())

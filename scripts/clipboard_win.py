#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Write an equation to the Windows clipboard in a Word-friendly format.

Two clipboard tracks are written at once:

* ``HTML Format`` (CF_HTML) containing MathML 3 Presentation MathML. Word
  converts this into a native, editable Office Math (OMML) equation on paste.
* ``CF_UNICODETEXT`` containing the ``$...$``-delimited LaTeX, so newer
  Microsoft 365 builds can also import it, and plain-text apps get readable text.

Uses only ctypes + the Python standard library (no pywin32 required).
"""
from __future__ import annotations

import ctypes
import sys
from ctypes import wintypes

CF_UNICODETEXT = 13
GMEM_MOVEABLE = 0x0002

_PREFIX = ('<html xmlns:o="urn:schemas-microsoft-com:office:office" '
           'xmlns:w="urn:schemas-microsoft-com:office:word" '
           'xmlns="http://www.w3.org/TR/REC-html40">'
           '<body><!--StartFragment-->')
_SUFFIX = '<!--EndFragment--></body></html>'
_PLACEHOLDER = ('Version:0.9\r\n'
                'StartHTML:0000000000\r\n'
                'EndHTML:0000000000\r\n'
                'StartFragment:0000000000\r\n'
                'EndFragment:0000000000\r\n')


def build_cf_html(fragment: str) -> bytes:
    """Build a valid CF_HTML payload with UTF-8 *byte* offsets."""
    b = lambda s: s.encode('utf-8')
    start_html = len(b(_PLACEHOLDER))
    start_frag = start_html + len(b(_PREFIX))
    end_frag = start_frag + len(b(fragment))
    end_html = end_frag + len(b(_SUFFIX))
    header = ('Version:0.9\r\n'
              'StartHTML:%010d\r\n'
              'EndHTML:%010d\r\n'
              'StartFragment:%010d\r\n'
              'EndFragment:%010d\r\n'
              % (start_html, end_html, start_frag, end_frag))
    return b(header + _PREFIX + fragment + _SUFFIX)


def _win32():
    if sys.platform != 'win32':
        raise RuntimeError('剪贴板写入仅支持 Windows；其他平台请使用 --docx 或 --pasteable')
    u = ctypes.WinDLL('user32', use_last_error=True)
    k = ctypes.WinDLL('kernel32', use_last_error=True)
    u.RegisterClipboardFormatW.argtypes = [wintypes.LPCWSTR]
    u.RegisterClipboardFormatW.restype = wintypes.UINT
    u.OpenClipboard.argtypes = [wintypes.HWND]
    u.OpenClipboard.restype = wintypes.BOOL
    u.EmptyClipboard.argtypes = []
    u.EmptyClipboard.restype = wintypes.BOOL
    u.SetClipboardData.argtypes = [wintypes.UINT, wintypes.HANDLE]
    u.SetClipboardData.restype = wintypes.HANDLE
    u.CloseClipboard.argtypes = []
    u.CloseClipboard.restype = wintypes.BOOL
    k.GlobalAlloc.argtypes = [wintypes.UINT, ctypes.c_size_t]
    k.GlobalAlloc.restype = wintypes.HGLOBAL
    k.GlobalLock.argtypes = [wintypes.HGLOBAL]
    k.GlobalLock.restype = ctypes.c_void_p
    k.GlobalUnlock.argtypes = [wintypes.HGLOBAL]
    k.GlobalUnlock.restype = wintypes.BOOL
    return u, k


def _set_global(u, k, fmt: int, data: bytes):
    h = k.GlobalAlloc(GMEM_MOVEABLE, len(data))
    if not h:
        raise ctypes.WinError(ctypes.get_last_error())
    ptr = k.GlobalLock(h)
    if not ptr:
        raise ctypes.WinError(ctypes.get_last_error())
    try:
        ctypes.memmove(ptr, data, len(data))
    finally:
        k.GlobalUnlock(h)
    if not u.SetClipboardData(fmt, h):
        raise ctypes.WinError(ctypes.get_last_error())


def set_equation(mathml: str, latex_text: str) -> dict:
    """Put both clipboard tracks in place. Returns a short status dict."""
    u, k = _win32()
    fmt = u.RegisterClipboardFormatW('HTML Format')
    if not fmt:
        raise ctypes.WinError(ctypes.get_last_error())
    html = build_cf_html(mathml)
    text = (latex_text + '\x00').encode('utf-16-le')
    # Retry a few times: Word/WPS may momentarily hold the clipboard open.
    import time
    for attempt in range(8):
        if u.OpenClipboard(None):
            break
        time.sleep(0.08)
    else:
        raise ctypes.WinError(ctypes.get_last_error())
    try:
        u.EmptyClipboard()
        _set_global(u, k, fmt, html)
        _set_global(u, k, CF_UNICODETEXT, text)
    finally:
        u.CloseClipboard()
    return {'format': 'HTML Format (MathML) + CF_UNICODETEXT',
            'html_bytes': len(html), 'text_chars': len(latex_text)}


if __name__ == '__main__':
    import argparse
    from latex2omml import latex_to_mathml
    ap = argparse.ArgumentParser(description='Write a LaTeX formula to the clipboard')
    ap.add_argument('latex')
    ap.add_argument('--display', action='store_true')
    a = ap.parse_args()
    mml, warns = latex_to_mathml(a.latex, a.display)
    delim = ('\\[' + a.latex + '\\]') if a.display else ('$' + a.latex + '$')
    print(set_equation(mml, delim))
    for w in warns:
        print('WARN: ' + w, file=sys.stderr)

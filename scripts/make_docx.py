#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Build a .docx whose equations are native editable OMML (no images, no MathType).

Zero third-party dependencies: the OOXML package is assembled with zipfile.
Word and WPS both open this file and treat every formula as an editable equation.
"""
from __future__ import annotations

import os
import zipfile
from xml.sax.saxutils import escape as _xesc

W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
M_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/math'

_CONTENT_TYPES = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
<Default Extension="xml" ContentType="application/xml"/>
<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>
<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>
</Types>'''

_RELS = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>
<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>
</Relationships>'''

_DOC_RELS = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>'''

_STYLES = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="%s"><w:docDefaults><w:rPrDefault><w:rPr>
<w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:eastAsia="SimSun" w:cs="Calibri"/>
<w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr></w:rPrDefault></w:docDefaults>
<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/>
<w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:eastAsia="SimSun"/><w:sz w:val="22"/></w:rPr>
</w:style></w:styles>''' % W_NS

_CORE = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties"
 xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/"
 xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
<dc:title>数学公式</dc:title><dc:creator>formula-to-word skill</dc:creator>
<cp:lastModifiedBy>formula-to-word skill</dc:lastModifiedBy>
<dcterms:created xsi:type="dcterms:W3CDTF">2026-01-01T00:00:00Z</dcterms:created>
<dcterms:modified xsi:type="dcterms:W3CDTF">2026-01-01T00:00:00Z</dcterms:modified>
</cp:coreProperties>'''

_APP = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"
 xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">
<Application>formula-to-word</Application><AppVersion>1.0</AppVersion>
</Properties>'''

_SECT = ('<w:sectPr><w:pgSz w:w="11906" w:h="16838"/>'
         '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" '
         'w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>')


def xe(s: str) -> str:
    return _xesc(str(s), {'"': '&quot;', "'": '&apos;'})


def text_run(text: str) -> str:
    if not text:
        return ''
    return '<w:r><w:t xml:space="preserve">%s</w:t></w:r>' % xe(text)


def build_document_xml(blocks) -> str:
    """blocks: list of ('display', omml_para_xml) | ('para', [('text', s) | ('math', omml_xml)])."""
    parts = []
    for kind, payload in blocks:
        if kind == 'display':
            parts.append('<w:p><w:pPr><w:jc w:val="center"/></w:pPr>%s</w:p>' % payload)
            continue
        body = ''.join(text_run(v) if t == 'text' else v for t, v in payload)
        parts.append('<w:p>%s</w:p>' % body)
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<w:document xmlns:w="%s" xmlns:m="%s"><w:body>%s%s</w:body></w:document>'
            % (W_NS, M_NS, ''.join(parts), _SECT))


def write_docx(path: str, blocks) -> str:
    os.makedirs(os.path.dirname(os.path.abspath(path)) or '.', exist_ok=True)
    files = {
        '[Content_Types].xml': _CONTENT_TYPES,
        '_rels/.rels': _RELS,
        'word/document.xml': build_document_xml(blocks),
        'word/_rels/document.xml.rels': _DOC_RELS,
        'word/styles.xml': _STYLES,
        'docProps/core.xml': _CORE,
        'docProps/app.xml': _APP,
    }
    with zipfile.ZipFile(path, 'w', zipfile.ZIP_DEFLATED) as z:
        # mimetype-like ordering: [Content_Types].xml must be first
        for name, content in files.items():
            # Fixed timestamp + fixed attributes: identical input -> identical bytes.
            info = zipfile.ZipInfo(name, date_time=(1980, 1, 1, 0, 0, 0))
            info.compress_type = zipfile.ZIP_DEFLATED
            info.external_attr = 0o600 << 16
            z.writestr(info, content.encode('utf-8'))
    return os.path.abspath(path)


def verify_docx(path: str) -> dict:
    """Sanity check: valid zip, well-formed document.xml, count OMML equations."""
    import xml.etree.ElementTree as ET
    with zipfile.ZipFile(path) as z:
        bad = z.testzip()
        doc = z.read('word/document.xml')
    ET.fromstring(doc)
    return {
        'valid_zip': bad is None,
        'oMath_count': doc.count(b'<m:oMath>'),
        'oMathPara_count': doc.count(b'<m:oMathPara>'),
        'size_bytes': os.path.getsize(path),
    }

"""Minimal .docx writer without external libraries: level 1-2 headings, paragraphs, bullet lists, a table.

    write_docx("MoM.docx", [("h1", "Heading"), ("p", "Text"), ("ul", ["item", "item"]),
                            ("table", [["Column", "Column"], ["value", "value"]])], marker="pm-kit:mom:…")

The first table row is the header (bold). The marker and the text hash are stored in the file properties (`marker_of`
reads the marker, `pristine` checks that the text was not edited in Word). Control characters that XML 1.0 forbids are
removed from the text.
The file can be read by `extract.py` from pptx-deck (`docx_dump`) and by Word.
"""
from __future__ import annotations

import re
import zipfile
from xml.sax.saxutils import escape as _escape, unescape

import plan as P

NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
CT = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
      '<Default Extension="xml" ContentType="application/xml"/>'
      '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
      '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>'
      '<Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>'
      '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/></Types>')
RELS = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>'
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/></Relationships>')
DOC_RELS = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
            '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/></Relationships>')


def escape(text):
    return _escape(P.xml_clean(text))


def _style(sid, name, size, bold=False, based=True):
    return ('<w:style w:type="paragraph" w:styleId="%s"><w:name w:val="%s"/>%s<w:qFormat/><w:pPr><w:spacing w:before="%d" w:after="80"/></w:pPr>'
            '<w:rPr>%s<w:sz w:val="%d"/></w:rPr></w:style>' % (sid, name, '<w:basedOn w:val="Normal"/>' if based else "",
                                                               240 if bold else 0, "<w:b/>" if bold else "", size))


STYLES = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles %s>'
          '<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri"/><w:sz w:val="22"/></w:rPr></w:rPrDefault></w:docDefaults>'
          '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:pPr><w:spacing w:after="80"/></w:pPr></w:style>'
          % NS + _style("Heading1", "heading 1", 32, True) + _style("Heading2", "heading 2", 26, True) + "</w:styles>")
NUMBERING = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:numbering %s><w:abstractNum w:abstractNumId="0">'
             '<w:multiLevelType w:val="hybridMultilevel"/><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="bullet"/>'
             '<w:lvlText w:val="•"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr></w:lvl></w:abstractNum>'
             '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>' % NS)


def _run(text, bold=False):
    return '<w:r>%s<w:t xml:space="preserve">%s</w:t></w:r>' % ("<w:rPr><w:b/></w:rPr>" if bold else "", escape(text))


def _para(text, style=None, bullet=False, bold=False):
    ppr = ""
    if style:
        ppr = '<w:pPr><w:pStyle w:val="%s"/></w:pPr>' % style
    elif bullet:
        ppr = '<w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr>'
    return "<w:p>%s%s</w:p>" % (ppr, _run(text, bold))


def _table(rows):
    border = "".join('<w:%s w:val="single" w:sz="4" w:space="0" w:color="999999"/>' % s
                     for s in ("top", "left", "bottom", "right", "insideH", "insideV"))
    out = ['<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/><w:tblBorders>%s</w:tblBorders></w:tblPr>' % border]
    for i, row in enumerate(rows):
        cells = "".join("<w:tc><w:tcPr><w:tcW w:w=\"0\" w:type=\"auto\"/></w:tcPr>%s</w:tc>" % _para(str(c), bold=i == 0)
                        for c in row)
        out.append("<w:tr>%s</w:tr>" % cells)
    out.append("</w:tbl>")
    return "".join(out) + "<w:p/>"  # empty paragraph: Word needs a paragraph after a table


def write_docx(path, blocks, marker=None, title=""):
    """blocks: ("h1"|"h2"|"p", text), ("ul", [items]), ("table", [rows])."""
    body = []
    for kind, val in blocks:
        if kind == "h1":
            body.append(_para(val, "Heading1"))
        elif kind == "h2":
            body.append(_para(val, "Heading2"))
        elif kind == "p":
            body.append(_para(val))
        elif kind == "ul":
            body += [_para(x, bullet=True) for x in val]
        elif kind == "table":
            body.append(_table(val))
        else:
            raise ValueError("unknown docx block: %s" % kind)
    doc = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document %s><w:body>%s'
           '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1134" w:right="1134" w:bottom="1134" w:left="1134"/></w:sectPr>'
           '</w:body></w:document>' % (NS, "".join(body)))
    core = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" '
            'xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:title>%s</dc:title><dc:description>%s</dc:description></cp:coreProperties>'
            % (escape(title), escape((marker + P.SHA_SEP + _text_sha(doc)) if marker else "")))
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", CT)
        z.writestr("_rels/.rels", RELS)
        z.writestr("word/document.xml", doc)
        z.writestr("word/_rels/document.xml.rels", DOC_RELS)
        z.writestr("word/styles.xml", STYLES)
        z.writestr("word/numbering.xml", NUMBERING)
        z.writestr("docProps/core.xml", core)


def _text_sha(doc):
    """Hash of the paragraph text of document.xml: Word changes the markup on save, but not the words."""
    paras = (unescape("".join(re.findall(r"<w:t(?:\s[^>]*)?>(.*?)</w:t>", p, re.S)))
             for p in re.findall(r"<w:p(?:\s[^>]*)?>.*?</w:p>", doc, re.S))
    return P.text_sha("\n".join(x for x in paras if x))


def _description(path):
    with zipfile.ZipFile(path) as z:
        m = re.search(r"<dc:description>(.*?)</dc:description>", z.read("docProps/core.xml").decode("utf-8"))
    return unescape(m.group(1)) if m and m.group(1) else None


def marker_of(path):
    return P.split_sha(_description(path))[0] or None


def pristine(path):
    """The file was written by write_docx and its text has not been edited since."""
    with zipfile.ZipFile(path) as z:
        doc = z.read("word/document.xml").decode("utf-8")
    return P.split_sha(_description(path))[1] == _text_sha(doc)

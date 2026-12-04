"""Minimal dependency-free .docx writer (a .docx is a zip of XML parts).

write_docx(path, blocks) where blocks come from core.build_document.
"""
import re
import zipfile
from xml.sax.saxutils import escape

_BAD_CHARS = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")

_CONTENT_TYPES = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
<Default Extension="xml" ContentType="application/xml"/>
<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
</Types>"""

_ROOT_RELS = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>"""

_DOC_RELS = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>"""

_NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'

# Title, Heading 1 ... Heading 9, in half-points
_SIZES = [40, 32, 28, 26, 24, 22, 22, 22, 22, 22]

SUGGESTED_FONTS = {"heading_font": "Cambria", "body_font": "Calibri", "body_size": 10}


def _font(name: str) -> str:
    return f'<w:rFonts w:ascii="{escape(name, {chr(34): "&quot;"})}" w:hAnsi="{escape(name, {chr(34): "&quot;"})}" ' \
           f'w:cs="{escape(name, {chr(34): "&quot;"})}" w:eastAsia="{escape(name, {chr(34): "&quot;"})}"/>'


def _styles_xml(fonts: dict) -> str:
    """fonts: heading_font / body_font (names) and body_size (pt). Any of them None = left out of the file
    so Word chooses. Headings are always bold."""
    hf, bf, bs = fonts.get("heading_font"), fonts.get("body_font"), fonts.get("body_size")
    sizes = [max(s, int(bs) * 2) for s in _SIZES] if bs else None

    def head(style_id, name, outline, idx):
        rpr = (_font(hf) if hf else "") + "<w:b/>"
        if sizes:
            rpr += f'<w:sz w:val="{sizes[idx]}"/><w:szCs w:val="{sizes[idx]}"/>'
        return (
            f'<w:style w:type="paragraph" w:styleId="{style_id}"><w:name w:val="{name}"/>'
            f'<w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:uiPriority w:val="{10 if idx == 0 else 9}"/>'
            f'<w:qFormat/><w:pPr><w:keepNext/><w:keepLines/><w:spacing w:before="240" w:after="80"/>'
            f'<w:outlineLvl w:val="{outline}"/></w:pPr><w:rPr>{rpr}</w:rPr></w:style>'
        )

    styles = [head("Title", "Title", 0, 0)]
    for lvl in range(1, 10):
        styles.append(head(f"Heading{lvl}", f"heading {lvl}", min(8, lvl), lvl))
    default_rpr = (_font(bf) if bf else "") + (f'<w:sz w:val="{int(bs) * 2}"/><w:szCs w:val="{int(bs) * 2}"/>' if bs else "")
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<w:styles {_NS}>'
        f'<w:docDefaults><w:rPrDefault><w:rPr>{default_rpr}</w:rPr></w:rPrDefault>'
        '<w:pPrDefault><w:pPr><w:spacing w:after="120" w:line="264" w:lineRule="auto"/></w:pPr></w:pPrDefault>'
        '</w:docDefaults>'
        '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>'
        + "".join(styles) + '</w:styles>'
    )


def _run_xml(run: dict) -> str:
    props = _font(run["font"]) if run.get("font") else ""
    if run.get("b"):
        props += "<w:b/>"
    if run.get("i"):
        props += "<w:i/>"
    if run.get("strike"):
        props += "<w:strike/>"
    if run.get("color"):
        props += f'<w:color w:val="{escape(str(run["color"]))}"/>'
    if run.get("size"):
        props += f'<w:sz w:val="{int(run["size"]) * 2}"/><w:szCs w:val="{int(run["size"]) * 2}"/>'
    if run.get("u"):
        props += '<w:u w:val="single"/>'
    if run.get("highlight"):
        props += f'<w:shd w:val="clear" w:color="auto" w:fill="{escape(str(run["highlight"]))}"/>'
    if run.get("sup"):
        props += '<w:vertAlign w:val="superscript"/>'
    elif run.get("sub"):
        props += '<w:vertAlign w:val="subscript"/>'
    rpr = f"<w:rPr>{props}</w:rPr>" if props else ""
    out = []
    for part in re.split(r"(\n|\t)", _BAD_CHARS.sub("", run["text"])):
        if part == "\n":
            out.append("<w:br/>")
        elif part == "\t":
            out.append("<w:tab/>")
        elif part:
            out.append(f'<w:t xml:space="preserve">{escape(part)}</w:t>')
    return f"<w:r>{rpr}{''.join(out)}</w:r>" if out else ""


def _block_xml(block: dict) -> str:
    if block["type"] == "heading":
        lvl = max(1, min(10, int(block["level"])))
        style = "Title" if lvl == 1 else f"Heading{lvl - 1}"  # 10 levels: Title, Heading 1-9
        text = escape(_BAD_CHARS.sub("", block["text"]))
        return (f'<w:p><w:pPr><w:pStyle w:val="{style}"/></w:pPr>'
                f'<w:r><w:t xml:space="preserve">{text}</w:t></w:r></w:p>')
    return "<w:p>" + "".join(_run_xml(r) for r in block["runs"]) + "</w:p>"


def write_docx(path: str, blocks: list, fonts: dict = None) -> None:
    """Heading level 1 uses the Title style, level n uses Heading n-1 (up to 10 levels).
    fonts: see _styles_xml; default is SUGGESTED_FONTS (Cambria bold headings, Calibri 10 body)."""
    body = "".join(_block_xml(b) for b in blocks) or "<w:p/>"
    sect = ('<w:sectPr><w:pgSz w:w="11906" w:h="16838"/>'
            '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" '
            'w:header="708" w:footer="708" w:gutter="0"/></w:sectPr>')
    document = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                f'<w:document {_NS}><w:body>{body}{sect}</w:body></w:document>')
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", _CONTENT_TYPES)
        z.writestr("_rels/.rels", _ROOT_RELS)
        z.writestr("word/document.xml", document)
        z.writestr("word/_rels/document.xml.rels", _DOC_RELS)
        z.writestr("word/styles.xml", _styles_xml(SUGGESTED_FONTS if fonts is None else fonts))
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

_HEADING_SIZES = [32, 28, 26, 24, 22, 22, 22, 22, 22]  # half-points


def _styles_xml() -> str:
    heads = []
    for lvl in range(1, 10):
        heads.append(
            f'<w:style w:type="paragraph" w:styleId="Heading{lvl}">'
            f'<w:name w:val="heading {lvl}"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/>'
            f'<w:uiPriority w:val="9"/><w:qFormat/>'
            f'<w:pPr><w:keepNext/><w:keepLines/><w:spacing w:before="240" w:after="80"/>'
            f'<w:outlineLvl w:val="{lvl - 1}"/></w:pPr>'
            f'<w:rPr><w:b/><w:sz w:val="{_HEADING_SIZES[lvl - 1]}"/></w:rPr></w:style>'
        )
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<w:styles {_NS}>'
        '<w:docDefaults><w:rPrDefault><w:rPr>'
        '<w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri" w:eastAsia="Calibri"/>'
        '<w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr></w:rPrDefault>'
        '<w:pPrDefault><w:pPr><w:spacing w:after="120" w:line="264" w:lineRule="auto"/></w:pPr></w:pPrDefault>'
        '</w:docDefaults>'
        '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>'
        + "".join(heads) + '</w:styles>'
    )


def _run_xml(run: dict) -> str:
    props = ""
    if run.get("b"):
        props += "<w:b/>"
    if run.get("i"):
        props += "<w:i/>"
    if run.get("u"):
        props += '<w:u w:val="single"/>'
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
        lvl = max(1, min(9, int(block["level"])))
        text = escape(_BAD_CHARS.sub("", block["text"]))
        return (f'<w:p><w:pPr><w:pStyle w:val="Heading{lvl}"/></w:pPr>'
                f'<w:r><w:t xml:space="preserve">{text}</w:t></w:r></w:p>')
    return "<w:p>" + "".join(_run_xml(r) for r in block["runs"]) + "</w:p>"


def write_docx(path: str, blocks: list) -> None:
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
        z.writestr("word/styles.xml", _styles_xml())

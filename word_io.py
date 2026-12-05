"""Exchange manuscript text with WordprocessingML packages."""

from io import BytesIO
from posixpath import normpath
import re
from urllib.parse import unquote
import xml.etree.ElementTree as ET
from zipfile import BadZipFile, ZIP_DEFLATED, ZipFile

from model import Document, normalize, valid_string, write_atomic


WORD = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
STRICT_WORD = "http://purl.oclc.org/ooxml/wordprocessingml/main"
RELATIONS = "http://schemas.openxmlformats.org/package/2006/relationships"
OFFICE_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
CONTENT_TYPES = "http://schemas.openxmlformats.org/package/2006/content-types"
WORD_TYPE = "application/vnd.openxmlformats-officedocument.wordprocessingml"
XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"
INVALID_XML = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\ufffe\uffff]")


def main_part(package):
    relationships = ET.fromstring(package.read("_rels/.rels"))
    for relation in relationships.findall(f"{{{RELATIONS}}}Relationship"):
        if (relation.get("Type", "").endswith("/officeDocument")
                and relation.get("TargetMode", "Internal") == "Internal"):
            part = normpath(unquote(relation.get("Target", "")).lstrip("/"))
            return ET.fromstring(package.read(part))
    raise ValueError("Word 文件缺少正文部分。")


def tagged_children(parent, prefix, names):
    for child in parent:
        if child.tag in names:
            yield child
        elif child.tag == prefix + "sdt":
            content = child.find(prefix + "sdtContent")
            if content is not None:
                yield from tagged_children(content, prefix, names)
        elif child.tag in (prefix + "customXml", prefix + "ins", prefix + "moveTo"):
            yield from tagged_children(child, prefix, names)


def paragraph_text(paragraph, prefix):
    # Retain the visible text inside links and inline content controls.
    skip = {prefix + name for name in ("pPr", "rPr", "sdtPr", "customXmlPr", "del", "moveFrom", "drawing", "pict", "object")}
    special = {prefix + "tab": "\t", prefix + "br": "\n", prefix + "cr": "\n",
               prefix + "noBreakHyphen": "\u2011", prefix + "softHyphen": "\xad"}
    parts = []
    stack = list(reversed(paragraph))
    while stack:
        item = stack.pop()
        if item.tag == prefix + "t":
            parts.append(item.text or "")
        elif item.tag in special:
            parts.append(special[item.tag])
        elif item.tag not in skip:
            stack.extend(reversed(item))
    return "".join(parts)


def body_lines(container, prefix):
    paragraph, table, row, cell = (prefix + name for name in ("p", "tbl", "tr", "tc"))
    for block in tagged_children(container, prefix, (paragraph, table)):
        if block.tag == paragraph:
            yield paragraph_text(block, prefix)
        else:
            for entry in tagged_children(block, prefix, (row,)):
                yield "\t".join("\n".join(body_lines(column, prefix))
                                for column in tagged_children(entry, prefix, (cell,)))


def load_docx(path):
    try:
        with ZipFile(path) as package:
            document = main_part(package)
    except (BadZipFile, ET.ParseError, KeyError, RuntimeError) as exc:
        raise ValueError("无法读取此 Word 文件。请确认它是有效且未加密的 .docx。") from exc
    for namespace in (WORD, STRICT_WORD):
        prefix = f"{{{namespace}}}"
        if document.tag == prefix + "document":
            body = document.find(prefix + "body")
            if body is not None:
                text = normalize("\n".join(body_lines(body, prefix)))
                if not valid_string(text):
                    raise ValueError("Word 正文包含无法编辑的字符。")
                return Document(text)
    raise ValueError("Word 文件缺少可读取的正文。")


def word_element(parent, name, **attributes):
    return ET.SubElement(parent, f"w:{name}", {f"w:{key}": value for key, value in attributes.items()})


def word_styles():
    styles = ET.Element("w:styles", {"xmlns:w": WORD})
    defaults = word_element(styles, "docDefaults")
    run = word_element(word_element(defaults, "rPrDefault"), "rPr")
    word_element(run, "rFonts", ascii="Times New Roman", hAnsi="Times New Roman", eastAsia="SimSun", cs="Times New Roman")
    word_element(run, "sz", val="24")
    word_element(run, "szCs", val="24")
    paragraph = word_element(word_element(defaults, "pPrDefault"), "pPr")
    word_element(paragraph, "spacing", after="120", line="264", lineRule="auto")
    return styles


def export_docx(path, text):
    text = normalize(text)
    if not valid_string(text) or INVALID_XML.search(text):
        raise ValueError("正文包含 Word 格式无法保存的字符。")
    document = ET.Element("w:document", {"xmlns:w": WORD})
    body = word_element(document, "body")
    for line in text.split("\n"):
        paragraph = word_element(body, "p")
        if line:
            run = word_element(paragraph, "r")
            for index, value in enumerate(line.split("\t")):
                if index:
                    word_element(run, "tab")
                if value:
                    ET.SubElement(run, "w:t", {XML_SPACE: "preserve"}).text = value
    section = word_element(body, "sectPr")
    word_element(section, "pgSz", w="12240", h="15840")
    word_element(section, "pgMar", top="1440", right="1440", bottom="1440", left="1440",
                 header="720", footer="720", gutter="0")

    content = ET.Element("Types", xmlns=CONTENT_TYPES)
    ET.SubElement(content, "Default", Extension="rels", ContentType="application/vnd.openxmlformats-package.relationships+xml")
    ET.SubElement(content, "Default", Extension="xml", ContentType="application/xml")
    ET.SubElement(content, "Override", PartName="/word/document.xml", ContentType=WORD_TYPE + ".document.main+xml")
    ET.SubElement(content, "Override", PartName="/word/styles.xml", ContentType=WORD_TYPE + ".styles+xml")
    root_links = ET.Element("Relationships", xmlns=RELATIONS)
    ET.SubElement(root_links, "Relationship", Id="rId1", Type=OFFICE_REL + "/officeDocument", Target="word/document.xml")
    word_links = ET.Element("Relationships", xmlns=RELATIONS)
    ET.SubElement(word_links, "Relationship", Id="rId1", Type=OFFICE_REL + "/styles", Target="styles.xml")

    output = BytesIO()
    with ZipFile(output, "w", ZIP_DEFLATED) as package:
        for name, element in (("[Content_Types].xml", content), ("_rels/.rels", root_links),
                              ("word/document.xml", document), ("word/styles.xml", word_styles()),
                              ("word/_rels/document.xml.rels", word_links)):
            package.writestr(name, ET.tostring(element, encoding="utf-8", xml_declaration=True))
    write_atomic(path, output.getvalue())

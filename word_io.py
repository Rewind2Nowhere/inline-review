"""Exchange manuscript text with WordprocessingML packages."""

from bisect import bisect_left, bisect_right
from base64 import b64decode, b64encode
from binascii import Error as Base64Error
from collections import defaultdict
from dataclasses import replace
from datetime import datetime, timezone
from hashlib import sha256
from io import BytesIO
import json
from posixpath import basename, dirname, join, normpath
import re
from urllib.parse import unquote
import xml.etree.ElementTree as ET
from zipfile import BadZipFile, ZIP_DEFLATED, ZipFile

from uuid import uuid4

from model import ArchivedReview, Document, Review, normalize, valid_string, write_atomic


WORD = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
STRICT_WORD = "http://purl.oclc.org/ooxml/wordprocessingml/main"
RELATIONS = "http://schemas.openxmlformats.org/package/2006/relationships"
OFFICE_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
CONTENT_TYPES = "http://schemas.openxmlformats.org/package/2006/content-types"
WORD_TYPE = "application/vnd.openxmlformats-officedocument.wordprocessingml"
XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"
INVALID_XML = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\ufffe\uffff]")
REVIEW_STAMP = "InlineReview/v1 "
LEGACY_CHILD = re.compile(r"第 ([2-9]|[1-5]\d|60) 层子批注（([^\n）]+)） · (.+)")
THREAD = "{http://schemas.microsoft.com/office/word/2012/wordml}"
PARAGRAPH_ID = "{http://schemas.microsoft.com/office/word/2010/wordml}paraId"


def part_target(part, target):
    target = unquote(target)
    return normpath(target.lstrip("/") if target.startswith("/") else join(dirname(part), target))


def main_part(package):
    relationships = ET.fromstring(package.read("_rels/.rels"))
    for relation in relationships.findall(f"{{{RELATIONS}}}Relationship"):
        if (relation.get("Type", "").endswith("/officeDocument")
                and relation.get("TargetMode", "Internal") == "Internal"):
            part = part_target("", relation.get("Target", ""))
            return part, ET.fromstring(package.read(part))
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


def paragraph_tokens(paragraph, prefix):
    # Retain the visible text inside links and inline content controls.
    skip = {prefix + name for name in ("pPr", "rPr", "sdtPr", "customXmlPr", "del", "moveFrom", "drawing", "pict", "object")}
    special = {prefix + "tab": "\t", prefix + "br": "\n", prefix + "cr": "\n",
               prefix + "noBreakHyphen": "\u2011", prefix + "softHyphen": "\xad"}
    markers = {prefix + name: name for name in ("commentRangeStart", "commentRangeEnd", "commentReference")}
    stack = list(reversed(paragraph))
    while stack:
        item = stack.pop()
        if item.tag == prefix + "t":
            yield normalize(item.text or "")
        elif item.tag in special:
            yield special[item.tag]
        elif item.tag in markers:
            yield markers[item.tag], item.get(prefix + "id")
        elif item.tag not in skip:
            stack.extend(reversed(item))


def paragraph_text(paragraph, prefix):
    return "".join(token for token in paragraph_tokens(paragraph, prefix) if isinstance(token, str))


def body_tokens(container, prefix):
    paragraph, table, row, cell = (prefix + name for name in ("p", "tbl", "tr", "tc"))
    separated = False
    for block in tagged_children(container, prefix, (paragraph, table)):
        if block.tag == paragraph:
            if separated:
                yield "\n"
            yield from paragraph_tokens(block, prefix)
            separated = True
        else:
            for entry in tagged_children(block, prefix, (row,)):
                if separated:
                    yield "\n"
                for index, column in enumerate(tagged_children(entry, prefix, (cell,))):
                    if index:
                        yield "\t"
                    yield from body_tokens(column, prefix)
                separated = True


def read_body(body, prefix):
    pieces = []
    anchors = defaultdict(dict)
    offset = 0
    for token in body_tokens(body, prefix):
        if isinstance(token, str):
            pieces.append(token)
            offset += len(token)
        else:
            name, identifier = token
            if identifier is not None:
                anchors[identifier].setdefault(name, offset)
    return "".join(pieces), anchors


def comment_parts(package, part):
    rels = join(dirname(part), "_rels", basename(part) + ".rels")
    try:
        relationships = ET.fromstring(package.read(rels))
    except KeyError:
        return {}
    parts = {}
    for relation in relationships.findall(f"{{{RELATIONS}}}Relationship"):
        kind = relation.get("Type", "").rsplit("/", 1)[-1]
        if kind in ("comments", "commentsExtended") and relation.get("TargetMode", "Internal") == "Internal":
            parts[kind] = ET.fromstring(package.read(part_target(part, relation.get("Target", ""))))
    return parts


def load_docx(path):
    try:
        with ZipFile(path) as package:
            part, document = main_part(package)
            for namespace in (WORD, STRICT_WORD):
                prefix = f"{{{namespace}}}"
                if document.tag != prefix + "document":
                    continue
                body = document.find(prefix + "body")
                if body is not None:
                    text, anchors = read_body(body, prefix)
                    if not valid_string(text):
                        raise ValueError("Word 正文包含无法编辑的字符。")
                    result = Document(text)
                    import_comments(result, anchors, comment_parts(package, part))
                    return result
    except (BadZipFile, ET.ParseError, KeyError, RuntimeError) as exc:
        raise ValueError("无法读取此 Word 文件。请确认它是有效且未加密的 .docx。") from exc
    raise ValueError("Word 文件缺少可读取的正文。")


def exported_stamp(paragraph, prefix):
    runs = paragraph.findall(prefix + "r")
    hidden = [run.find(prefix + "rPr/" + prefix + "vanish") is not None for run in runs]
    if not any(hidden):
        return False, None
    stamp = paragraph_text(paragraph, prefix)
    if not stamp.startswith(REVIEW_STAMP):
        return False, None
    if not all(hidden):
        return True, None
    try:
        payload = json.loads(b64decode(stamp[len(REVIEW_STAMP):], validate=True))
        if isinstance(payload, dict):
            return True, payload
    except (Base64Error, ValueError, RecursionError):
        pass
    return True, None


def read_comment(comment, prefix):
    paragraphs = list(tagged_children(comment, prefix, {prefix + "p"}))
    stamped, payload = exported_stamp(paragraphs[-1], prefix) if paragraphs else (False, None)
    if stamped:
        paragraphs.pop()
    note = "\n".join(paragraph_text(paragraph, prefix) for paragraph in paragraphs)
    if not valid_string(note):
        note = note.replace("\x00", "\ufffd")
    stamp = comment.get(prefix + "date", "")
    if stamp:
        try:
            if datetime.fromisoformat(stamp).utcoffset() is None:
                stamp = ""
        except ValueError:
            stamp = ""
    return note, comment.get(prefix + "author", ""), stamp, stamped, payload


def restore_exported(payload, note, excerpt):
    if payload is None or payload.get("visible_sha256") != sha256(note.encode("utf-8")).hexdigest():
        return None
    try:
        snapshot = Document.deserialize(payload.get("project"))
    except (ValueError, RecursionError):
        return None
    if (snapshot.text == excerpt and len(snapshot.reviews) == 1 and
            (snapshot.reviews[0].start, snapshot.reviews[0].end) == (0, len(excerpt))):
        return snapshot.reviews[0]
    return None


def restore_legacy_comment(note, start, end, author, stamp):
    # Old exports had no machine-readable payload. Accept only a complete, unambiguous nested layout.
    if not any(LEGACY_CHILD.fullmatch(line) for line in note.split("\n")):
        return None
    root = Review(uuid4().hex, start, end, author=author, timestamp=stamp)
    parents = [root]
    child_count = 0
    for line in note.split("\n"):
        item = parents[-1]
        match = LEGACY_CHILD.fullmatch(line)
        if match:
            depth, child_author, excerpt = match.groups()
            depth = int(depth)
            if depth > len(parents) + 1:
                return None
            parents = parents[:depth - 1]
            parent = parents[-1]
            offset = parent.proposal.find(excerpt)
            if offset < 0 or parent.proposal.find(excerpt, offset + 1) >= 0:
                return None
            if parent.draft is None:
                parent.draft = Document(parent.proposal)
            item = Review(uuid4().hex, offset, offset + len(excerpt),
                          author="" if child_author == "未署名" else child_author)
            parent.draft.reviews.append(item)
            parents.append(item)
            child_count += 1
        elif line == "状态：待复核" and not (item.needs_review or item.note or item.proposal or item.draft):
            item.needs_review = True
        elif line.startswith("批注：") and not (item.note or item.proposal or item.draft):
            item.note = line.removeprefix("批注：")
        elif line.startswith("修改建议：") and not (item.proposal or item.draft):
            item.proposal = line.removeprefix("修改建议：")
            if item.proposal == "删除原文":
                return None
        else:
            return None
    return root if child_count and root.note else None


def import_comments(doc, anchors, parts):
    comments = parts.get("comments")
    if comments is None:
        return
    prefix = comments.tag.removesuffix("comments")
    if prefix not in (f"{{{WORD}}}", f"{{{STRICT_WORD}}}"):
        return
    rows = {comment.get(prefix + "id"): comment for comment in comments.findall(prefix + "comment")
            if comment.get(prefix + "id") is not None}
    paragraph_ids = {paragraph.get(PARAGRAPH_ID): identifier for identifier, comment in rows.items()
                     for paragraph in comment.iter(prefix + "p") if paragraph.get(PARAGRAPH_ID)}
    threads = parts.get("commentsExtended")
    parents = {}
    if threads is not None:
        for row in threads.findall(THREAD + "commentEx"):
            child = paragraph_ids.get(row.get(THREAD + "paraId"))
            parent = paragraph_ids.get(row.get(THREAD + "paraIdParent"))
            if child is not None and parent is not None:
                parents[child] = parent
    for identifier, comment in rows.items():
        note, author, stamp, stamped, payload = read_comment(comment, prefix)
        source = identifier
        seen = set()
        while source not in anchors and source in parents and source not in seen:
            seen.add(source)
            source = parents[source]
        points = anchors.get(source, {})
        start, end = points.get("commentRangeStart"), points.get("commentRangeEnd")
        exact = start is not None and end is not None and start < end
        if not exact:
            point = points.get("commentReference", start if start is not None else end)
            if point is None or not doc.text:
                doc.archive.append(ArchivedReview(uuid4().hex, None, "", note, "", False,
                                                  "anchor-edited", author=author, timestamp=stamp, word_unanchored=True))
                continue
            start = min(point, len(doc.text) - 1)
            end = start + 1
        restored = restore_exported(payload, note, doc.text[start:end]) if exact else None
        if restored:
            doc.reviews.append(replace(restored, id=uuid4().hex, start=start, end=end))
        else:
            legacy = restore_legacy_comment(note, start, end, author, stamp) if exact and not stamped else None
            doc.reviews.append(legacy or Review(uuid4().hex, start, end, note=note, needs_review=not exact,
                                                author=author, timestamp=stamp,
                                                review_context=None if exact else "Word 批注仅有定位点"))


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


def append_run(paragraph, text, *, hidden=False):
    if text:
        run = word_element(paragraph, "r")
        if hidden:
            word_element(word_element(run, "rPr"), "vanish")
        for index, value in enumerate(text.split("\t")):
            if index:
                word_element(run, "tab")
            if value:
                ET.SubElement(run, "w:t", {XML_SPACE: "preserve"}).text = value


def comment_lines(review, level=1):
    if review.needs_review:
        yield "状态：待复核"
    if review.note:
        yield "批注：" + review.note
    if review.proposal or review.delete_empty:
        yield "修改建议：" + (review.proposal or "删除原文")
    if review.draft:
        for child, _, depth in review.draft.tree():
            excerpt = review.draft.text[child.start:child.end]
            child_level = level + depth + 1
            yield f"第 {child_level} 层子批注（{child.author or '未署名'}） · {excerpt}"
            yield from comment_lines(child, child_level)


def current_word_review(review):
    draft = review.draft
    if draft:
        draft = Document(draft.text, [current_word_review(item) for item in draft.reviews])
    return replace(review, draft=draft, versions=[], active_version=None)


def word_comments(reviews, body):
    comments = ET.Element("w:comments", {"xmlns:w": WORD})
    starts, ends = defaultdict(list), defaultdict(list)
    for review in reviews:
        text = normalize("\n".join(comment_lines(review)))
        if not text or not 0 <= review.start < review.end <= len(body):
            continue
        if INVALID_XML.search(text) or not valid_string(text):
            raise ValueError("批注包含 Word 格式无法保存的字符。")
        comment_id = str(len(comments))
        author = review.author or "未署名"
        if INVALID_XML.search(author) or not valid_string(author):
            raise ValueError("批注署名包含 Word 格式无法保存的字符。")
        info = {"id": comment_id, "author": author}
        if review.timestamp:
            info["date"] = datetime.fromisoformat(review.timestamp).astimezone(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
        comment = word_element(comments, "comment", **info)
        for line in text.split("\n"):
            append_run(word_element(comment, "p"), line)
        excerpt = body[review.start:review.end]
        selected = replace(current_word_review(review), start=0, end=len(excerpt), legacy_parent=None)
        payload = {"project": Document(excerpt, [selected]).serialize(),
                   "visible_sha256": sha256(text.encode("utf-8")).hexdigest()}
        stamp = REVIEW_STAMP + b64encode(json.dumps(payload, ensure_ascii=False).encode("utf-8")).decode("ascii")
        hidden = word_element(comment, "p")
        for index in range(0, len(stamp), 2048):
            append_run(hidden, stamp[index:index + 2048], hidden=True)
        starts[review.start].append(comment_id)
        ends[review.end].append(comment_id)
    return comments, starts, ends


def export_docx(path, text, reviews=()):
    text = normalize(text)
    if not valid_string(text) or INVALID_XML.search(text):
        raise ValueError("正文包含 Word 格式无法保存的字符。")
    document = ET.Element("w:document", {"xmlns:w": WORD})
    body = word_element(document, "body")
    comments, starts, ends = word_comments(reviews, text)
    boundaries = sorted(starts.keys() | ends.keys())
    offset = 0
    for line in text.split("\n"):
        paragraph = word_element(body, "p")
        cursor = 0
        for point in boundaries[bisect_left(boundaries, offset):bisect_right(boundaries, offset + len(line))]:
            column = point - offset
            append_run(paragraph, line[cursor:column])
            for identifier in ends.get(point, ()):
                word_element(paragraph, "commentRangeEnd", id=identifier)
                word_element(word_element(paragraph, "r"), "commentReference", id=identifier)
            for identifier in starts.get(point, ()):
                word_element(paragraph, "commentRangeStart", id=identifier)
            cursor = column
        append_run(paragraph, line[cursor:])
        offset += len(line) + 1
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
    parts = {"[Content_Types].xml": content, "_rels/.rels": root_links, "word/document.xml": document,
             "word/styles.xml": word_styles(), "word/_rels/document.xml.rels": word_links}
    if len(comments):
        ET.SubElement(content, "Override", PartName="/word/comments.xml", ContentType=WORD_TYPE + ".comments+xml")
        ET.SubElement(word_links, "Relationship", Id="rId2", Type=OFFICE_REL + "/comments", Target="comments.xml")
        parts["word/comments.xml"] = comments

    output = BytesIO()
    with ZipFile(output, "w", ZIP_DEFLATED) as package:
        for name, element in parts.items():
            package.writestr(name, ET.tostring(element, encoding="utf-8", xml_declaration=True))
    write_atomic(path, output.getvalue())

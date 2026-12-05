"""Read local projects and exchange review suggestions with agents."""

import argparse
from copy import deepcopy
from hashlib import sha256
import json
from pathlib import Path
import sys

from model import Document, normalize, valid_string, version_number


FORMAT = "inline-review-agent-v1"
AUTHOR_PREFIX = "Agent · "


def project_token(doc):
    encoded = json.dumps(doc.serialize(), ensure_ascii=False, sort_keys=True, separators=(",", ":"))
    return sha256(encoded.encode("utf-8")).hexdigest()


def active_reviews(doc, owner=None):
    """Yield the active reviews and the text their offsets address."""
    for item, _, _ in doc.tree():
        yield doc, item, owner
        if item.draft:
            yield from active_reviews(item.draft, item.id)


def inspect_project(doc):
    return {
        "format": FORMAT,
        "base": project_token(doc),
        "text": doc.text,
        "reviews": [
            {"id": item.id, "parent": owner, "start": item.start, "end": item.end,
             "original": area.text[item.start:item.end], "version": version_number(item),
             "note": item.note, "proposal": item.proposal, "delete_empty": item.delete_empty,
             "needs_review": item.needs_review, "author": item.author, "timestamp": item.timestamp}
            for area, item, owner in active_reviews(doc)
        ],
    }


def prepare_suggestions(doc, batch):
    """Validate the whole batch against the inspected project before producing a changed copy."""
    if not isinstance(batch, dict) or batch.get("format") != FORMAT:
        raise ValueError("无法识别 Agent 建议文件格式。")
    if batch.get("base") != project_token(doc):
        raise ValueError("文稿与 Agent 读取时已不同。请重新导出快照，或保存项目后让 Agent 重新读取。")
    author = batch.get("author")
    if not valid_string(author) or not (0 < len(author.strip()) <= 32) or "\n" in author or "\r" in author:
        raise ValueError("作者名须为 1 至 32 个字符，且只能占一行。")
    author = AUTHOR_PREFIX + author.strip()
    entries = batch.get("suggestions")
    if not isinstance(entries, list) or not entries:
        raise ValueError("建议文件至少需要包含一条建议。")

    updated = deepcopy(doc)
    reviews = {}
    for _, item, _ in active_reviews(updated):
        reviews[item.id] = item if item.id not in reviews else None
    for index, entry in enumerate(entries, start=1):
        try:
            add_suggestion(updated, reviews, entry, author)
        except ValueError as exc:
            raise ValueError(f"第 {index} 条建议：{exc}") from exc
    return updated, author, len(entries)


def add_suggestion(doc, reviews, entry, author):
    if not isinstance(entry, dict):
        raise ValueError("必须为 JSON 对象。")
    unknown = set(entry) - {"parent", "review_id", "start", "end", "original", "note", "proposal", "delete_empty"}
    if unknown:
        raise ValueError(f"无法识别字段 {', '.join(sorted(unknown))}。")
    parent_id = entry.get("parent")
    area = doc
    if parent_id is not None:
        if not isinstance(parent_id, str) or reviews.get(parent_id) is None:
            raise ValueError("父批注须在当前版本分支中唯一匹配。")
        parent = reviews[parent_id]
        if parent.draft is None:
            parent.draft = Document(parent.proposal)
        area = parent.draft
    start, end = entry.get("start"), entry.get("end")
    if type(start) is not int or type(end) is not int or not 0 <= start < end <= len(area.text):
        raise ValueError("选区超出正文或父修改稿范围。")
    if entry.get("original") != area.text[start:end]:
        raise ValueError("选区原文与文稿不一致。")
    note, proposal = entry.get("note", ""), entry.get("proposal", "")
    delete = entry.get("delete_empty", False)
    if not valid_string(note) or not valid_string(proposal) or type(delete) is not bool:
        raise ValueError("批注和修改稿须为有效文本，删除标记须为布尔值。")
    if not (note or proposal or delete) or (delete and proposal):
        raise ValueError("请填写批注、修改稿或明确的删除建议。")

    review_id = entry.get("review_id")
    if review_id is not None:
        item = area.get(review_id) if isinstance(review_id, str) else None
        if item is None or (item.start, item.end) != (start, end):
            raise ValueError("指定批注与选区不一致。")
    else:
        matches = [item for item in area.reviews if (item.start, item.end) == (start, end)]
        if len(matches) > 1:
            raise ValueError("此处有多条批注，请指定 review_id。")
        item = matches[0] if matches else area.add(start, end)
    active_number = version_number(item)
    item.revise(author, normalize(note), normalize(proposal), delete, checkpoint=True)
    item.select_version(active_number)


def main():
    parser = argparse.ArgumentParser(description="Inspect an .ireview project for a local agent.")
    parser.add_argument("command", choices=("inspect",))
    parser.add_argument("project", type=Path)
    args = parser.parse_args()
    try:
        doc = Document.load(args.project)
        sys.stdout.reconfigure(encoding="utf-8")
        print(json.dumps(inspect_project(doc), ensure_ascii=False, indent=2))
    except (OSError, ValueError, RecursionError) as exc:
        parser.exit(1, f"{exc}\n")


if __name__ == "__main__":
    main()

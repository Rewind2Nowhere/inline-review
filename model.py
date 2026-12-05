"""Document, range edits and the versioned project file."""

from copy import deepcopy
from dataclasses import dataclass, field
import codecs
from datetime import datetime, timezone
import json
import os
from pathlib import Path
import tempfile
from uuid import uuid4


FORMAT = "inline-review"
VERSION = 6


def normalize(text):
    return text.replace("\r\n", "\n").replace("\r", "\n")


@dataclass(frozen=True)
class Revision:
    author: str
    timestamp: str
    note: str
    proposal: str
    delete_empty: bool
    draft: "Document | None" = None


def versions_of(review):
    position = review.active_version if review.active_version is not None else len(review.versions)
    return (*review.versions[:position], current_revision(review), *review.versions[position:])


def current_revision(review):
    return Revision(review.author, review.timestamp, review.note, review.proposal, review.delete_empty, review.draft)


def version_number(review):
    if isinstance(review, ArchivedReview) and review.applied_version is not None:
        return review.applied_version
    return review.active_version + 1 if review.active_version is not None else len(review.versions) + 1


@dataclass
class Review:
    id: str
    start: int
    end: int
    note: str = ""
    proposal: str = ""
    delete_empty: bool = False
    draft: "Document | None" = None
    needs_review: bool = False
    legacy_parent: str | None = None
    author: str = ""
    timestamp: str = ""
    versions: list[Revision] = field(default_factory=list)
    review_context: str | None = None
    active_version: int | None = None

    def mark_for_review(self, excerpt):
        if self.review_context is None:
            self.review_context = excerpt
        self.needs_review = True

    def confirm_context(self):
        self.needs_review = False
        self.review_context = None

    def revise(self, author, note, proposal, delete_empty, timestamp=None, *, overwrite_own=False, checkpoint=False,
               previous=None, base=None):
        prior = previous or self
        old = (prior.note, prior.proposal, prior.delete_empty)
        different_draft = base is not None and base.draft is not self.draft
        if old == (note, proposal, delete_empty) and not checkpoint and not different_draft:
            return False
        keep_previous = checkpoint or base is not None or not overwrite_own or self.author != author
        if keep_previous and (self.author or self.timestamp or any(old)):
            self.versions.insert(version_number(self) - 1, previous or deepcopy(current_revision(self)))
            self.active_version = None
        if different_draft:
            self.draft = deepcopy(base.draft)
        self.note = note
        self.set_proposal(proposal)
        self.delete_empty = delete_empty
        self.author = author
        self.timestamp = timestamp or datetime.now(timezone.utc).isoformat(timespec="microseconds")
        return True

    def select_version(self, number):
        if number == version_number(self) or not 1 <= number <= len(self.versions) + 1:
            return False
        versions = list(versions_of(self))
        selected = versions.pop(number - 1)
        self.versions = versions
        self.active_version = number - 1 if number <= len(versions) else None
        self.author, self.timestamp = selected.author, selected.timestamp
        self.note, self.proposal, self.delete_empty = selected.note, selected.proposal, selected.delete_empty
        self.draft = selected.draft
        return True

    def set_proposal(self, value):
        if self.draft is not None and value != self.draft.text:
            old = self.draft.text
            start = 0
            while start < min(len(old), len(value)) and old[start] == value[start]:
                start += 1
            end, new_end = len(old), len(value)
            while end > start and new_end > start and old[end - 1] == value[new_end - 1]:
                end -= 1
                new_end -= 1
            self.draft.replace(start, end, value[start:new_end])
        self.proposal = value

    @property
    def ready(self):
        return bool(self.proposal) or self.delete_empty

    @property
    def applicable(self):
        return self.ready and not self.needs_review


@dataclass
class ArchivedReview:
    id: str
    parent_id: str | None
    excerpt: str
    note: str
    proposal: str
    delete_empty: bool
    reason: str
    draft: "Document | None" = None
    needs_review: bool = False
    author: str = ""
    timestamp: str = ""
    versions: list[Revision] = field(default_factory=list)
    review_context: str | None = None
    active_version: int | None = None
    applied_version: int | None = None
    word_unanchored: bool = False


@dataclass
class Document:
    text: str = ""
    reviews: list[Review] = field(default_factory=list)
    archive: list[ArchivedReview] = field(default_factory=list)
    mcp_imports: set[str] = field(default_factory=set)

    def get(self, review_id):
        return next((review for review in self.reviews if review.id == review_id), None)

    def tree(self):
        """Keep older projects' explicit body hierarchy alongside new sibling anchors."""
        by_id = {item.id: item for item in self.reviews}
        groups = {}
        for item in sorted(self.reviews, key=lambda review: (review.start, -review.end)):
            parent = by_id.get(item.legacy_parent)
            parent_id = parent.id if parent and parent.start <= item.start < item.end <= parent.end else None
            groups.setdefault(parent_id, []).append(item)
        stack = [(item, None, 0) for item in reversed(groups.get(None, []))]
        while stack:
            item, parent_id, depth = stack.pop()
            yield item, parent_id, depth
            stack.extend((child, item.id, depth + 1) for child in reversed(groups.get(item.id, [])))

    def add(self, start, end):
        if not 0 <= start < end <= len(self.text):
            raise ValueError("请先选中一段正文。")
        matching = [review for review, _, _ in self.tree()
                    if (review.start, review.end) == (start, end)]
        if matching:
            return matching[-1]
        review = Review(uuid4().hex, start, end)
        self.reviews.append(review)
        return review

    def _archive(self, review, parent_id, reason):
        applied = reason == "applied"
        self.archive.append(ArchivedReview(
            review.id, parent_id, self.text[review.start:review.end],
            review.note, review.proposal, review.delete_empty, reason,
            review.draft, review.needs_review, review.author, review.timestamp,
            [] if applied else list(review.versions), review.review_context, None if applied else review.active_version,
            version_number(review) if applied else None,
        ))

    def dismiss(self, review_id):
        for review, parent_id, _ in self.tree():
            if review.id == review_id:
                self._archive(review, parent_id, "dismissed")
                self.reviews.remove(review)
                return

    def delete_review_tree(self, review_id):
        review = self.get(review_id)
        if review is not None:
            removed = {review_id, *(child.id for child, _ in self.legacy_children(review))}
            self.reviews = [item for item in self.reviews if item.id not in removed]

    def reanchor(self, review, start, end):
        self.check_reanchor(review, start, end)
        review.start, review.end = start, end

    def check_reanchor(self, review, start, end):
        if self.get(review.id) is not review or not 0 <= start < end <= len(self.text):
            raise ValueError("请在原来的文字层选中一段连续文字。")
        if any(item is not review and (item.start, item.end) == (start, end) for item in self.reviews):
            raise ValueError("这个范围已属于另一条批注。请选择不同的范围。")

    def replace(self, start, end, replacement, applied_id=None):
        """Rebase intact anchors and archive anchors consumed or cut by the edit."""
        replacement = normalize(replacement)
        if "\x00" in replacement:
            raise ValueError("正文不能包含空字符。")
        same_text = self.text[start:end] == replacement
        if applied_id is None and same_text:
            return 0
        delta = len(replacement) - (end - start)
        archive_before = len(self.archive)
        rows = list(self.tree())
        survivors = []
        for review, parent_id, _ in rows:
            left, right = review.start, review.end
            if review.id == applied_id:
                self._archive(review, parent_id, "applied")
                continue
            if same_text or right <= start:
                pass
            elif left >= end:
                review.start += delta
                review.end += delta
            elif applied_id is not None:
                if start <= left and right <= end:
                    self._archive(review, parent_id, "covered")
                    continue
                if left <= start and end <= right:
                    review.end += delta
                elif left < start:
                    review.end = start
                else:
                    review.start = start + len(replacement)
                    review.end += delta
                review.mark_for_review(self.text[left:right])
            elif left <= start and end <= right and right + delta > left:
                review.end += delta
            else:
                reason = "covered" if applied_id else "anchor-edited"
                self._archive(review, parent_id, reason)
                continue
            survivors.append(review)
        self.reviews = survivors
        parents = {review.id: parent_id for review, parent_id, _ in self.tree()}
        for review in self.reviews:
            review.legacy_parent = parents.get(review.id)
        self.text = self.text[:start] + replacement + self.text[end:]
        return len(self.archive) - archive_before

    def covered_by(self, review):
        if self.text[review.start:review.end] == review.proposal:
            return []
        migrating = {item.id for item, *_ in self.legacy_children(review)} if review.proposal else set()
        return [item for item in self.reviews if item is not review
                and item.id not in migrating and review.start <= item.start and item.end <= review.end]

    def legacy_children(self, review):
        """Older files attached children to the same text layer as their parent."""
        owners = {review.id}
        for item, parent, _ in self.tree():
            if parent in owners:
                owners.add(item.id)
                yield item, parent

    def relocate_legacy_children(self, review):
        if not review.proposal:
            return []
        children = list(self.legacy_children(review))
        mapped = {review.id: (0, len(review.proposal))}
        same_text = self.text[review.start:review.end] == review.proposal
        for child, parent in children:
            begin, end = mapped[parent]
            if same_text:
                begin, end = child.start - review.start, child.end - review.start
            else:
                excerpt = self.text[child.start:child.end]
                found = review.proposal.find(excerpt, begin, end)
                if found >= 0 and review.proposal.find(excerpt, found + 1, end) == -1:
                    begin, end = found, found + len(excerpt)
                else:
                    child.mark_for_review(excerpt)
            mapped[child.id] = (begin, end)
            child.start, child.end = review.start + begin, review.start + end
            if parent == review.id:
                child.legacy_parent = None
        return [item for item, _ in children]

    def batch(self, candidates=None):
        if candidates is None:
            candidates = self.reviews
        ready = sorted((review for review in candidates if review.applicable), key=lambda item: (item.start, -item.end))
        conflicts = set()
        furthest = None
        for review in ready:
            if furthest is not None and review.start < furthest.end:
                conflicts.update((furthest.id, review.id))
            if furthest is None or review.end > furthest.end:
                furthest = review
        return ([review for review in ready if review.id not in conflicts],
                [review for review in ready if review.id in conflicts])

    def apply(self, reviews):
        applied = 0
        promoted = 0
        for review in sorted(reviews, key=lambda item: item.start, reverse=True):
            if not review.applicable or self.get(review.id) is not review:
                continue
            legacy = self.relocate_legacy_children(review)
            if legacy:
                migrated_ids = {child.id for child in legacy}
                self.reviews = [item for item in self.reviews if item.id not in migrated_ids]
            self.replace(review.start, review.end, review.proposal, review.id)
            review.versions.clear()
            review.active_version = None
            applied += 1
            self.reviews.extend(legacy)
            promoted += len(legacy)
            if review.draft:
                children = review.draft.reviews
                review.draft.reviews = []
                for child in children:
                    child.start += review.start
                    child.end += review.start
                self.reviews.extend(children)
                promoted += len(children)
        return applied, promoted

    def serialize(self):
        def with_draft(item):
            row = vars(item).copy()
            if item.draft is None:
                row.pop("draft")
            else:
                row["draft"] = item.draft.serialize()
            return row

        def record(review):
            row = with_draft(review)
            row.pop("legacy_parent", None)
            if row.get("word_unanchored") is False:
                row.pop("word_unanchored")
            row["versions"] = [with_draft(version) for version in review.versions]
            return row
        return {
            "format": FORMAT, "version": VERSION, "text": self.text,
            "reviews": [{**record(review), "parent_id": parent} for review, parent, _ in self.tree()],
            "archive": [record(review) for review in self.archive],
            **({"mcp_imports": sorted(self.mcp_imports)} if self.mcp_imports else {}),
        }

    @classmethod
    def load(cls, path):
        return cls.deserialize(json.loads(path.read_text(encoding="utf-8-sig")))

    @classmethod
    def deserialize(cls, data, depth=0):
        if depth > 60 or not isinstance(data, dict) or data.get("format") != FORMAT or data.get("version") not in (1, 2, 3, 4, 5, VERSION):
            raise ValueError("项目格式或版本无法识别。")
        text = data.get("text")
        records, history = data.get("reviews"), data.get("archive")
        if (not valid_string(text) or "\r" in text
                or not isinstance(records, list) or not isinstance(history, list)):
            raise ValueError("项目缺少有效的正文或批注数据。")
        imported = data.get("mcp_imports", [])
        if not isinstance(imported, list) or any(
                not valid_string(key) or len(key) != 64 or set(key) - set("0123456789abcdef") for key in imported):
            raise ValueError("项目中的 MCP 建议记录无效。")
        doc = cls(text, mcp_imports=set(imported))
        ids = set()
        parents = {}
        for row in records + history:
            if (not isinstance(row, dict) or not valid_string(row.get("id")) or not row["id"]
                    or row["id"] in ids or not valid_string(row.get("note"))
                    or not valid_string(row.get("proposal")) or "\r" in row["proposal"]
                    or type(row.get("delete_empty")) is not bool
                    or type(row.get("needs_review", False)) is not bool
                    or "parent_id" not in row
                    or (row["parent_id"] is not None and not valid_string(row["parent_id"]))):
                raise ValueError("项目中的批注内容或标识无效。")
            ids.add(row["id"])

        def draft_for(row):
            if "draft" not in row:
                return None
            draft = cls.deserialize(row["draft"], depth + 1)
            if draft.text != row["proposal"]:
                raise ValueError("修改稿与子批注的正文不一致。")
            return draft

        def revision_info(row):
            def read_revision(value, include_draft=False):
                if not isinstance(value, dict):
                    raise ValueError("批注版本格式无效。")
                author, timestamp = value.get("author", ""), value.get("timestamp", "")
                note, proposal, delete_empty = value.get("note"), value.get("proposal"), value.get("delete_empty")
                if (not all(valid_string(item) for item in (author, timestamp, note, proposal))
                        or "\r" in proposal or type(delete_empty) is not bool):
                    raise ValueError("批注版本中的作者、时间或内容无效。")
                if timestamp:
                    try:
                        if datetime.fromisoformat(timestamp).utcoffset() is None:
                            raise ValueError()
                    except ValueError as exc:
                        raise ValueError("批注时间戳须含有效的时区。") from exc
                return Revision(author, timestamp, note, proposal, delete_empty, draft_for(value) if include_draft else None)

            current = read_revision(row)
            history = row.get("versions", [])
            if not isinstance(history, list):
                raise ValueError("批注版本列表无效。")
            active_version = row.get("active_version")
            if active_version is not None and (type(active_version) is not int or not 0 <= active_version < len(history)):
                raise ValueError("当前批注版本超出范围。")
            context = row.get("review_context")
            if context is not None and not valid_string(context):
                raise ValueError("批注中的原选区无效。")
            return {"author": current.author, "timestamp": current.timestamp, "review_context": context,
                    "versions": [read_revision(version, True) for version in history], "active_version": active_version}

        for row in records:
            start, end = row.get("start"), row.get("end")
            if type(start) is not int or type(end) is not int or not 0 <= start < end <= len(text):
                raise ValueError("项目中的批注位置超出正文范围。")
            doc.reviews.append(Review(row["id"], start, end, row["note"], row["proposal"], row["delete_empty"],
                                      draft_for(row), row.get("needs_review", False), row["parent_id"], **revision_info(row)))
            parents[row["id"]] = row["parent_id"]
        resolved = {review.id: parent for review, parent, _ in doc.tree()}
        if resolved != parents:
            raise ValueError("项目中的批注层级与选区不一致。")

        for row in history:
            if (not valid_string(row.get("excerpt")) or row.get("reason") not in
                    ("applied", "covered", "anchor-edited", "dismissed")
                    or type(row.get("word_unanchored", False)) is not bool):
                raise ValueError("项目中的归档记录无效。")
            applied_version = row.get("applied_version")
            if applied_version is not None and (type(applied_version) is not int or applied_version < 1
                                                or row["reason"] != "applied" or row.get("versions")):
                raise ValueError("归档中的应用版本无效。")
            doc.archive.append(ArchivedReview(row["id"], row["parent_id"], row["excerpt"],
                                               row["note"], row["proposal"], row["delete_empty"], row["reason"],
                                               draft_for(row), row.get("needs_review", False),
                                               applied_version=applied_version,
                                               word_unanchored=row.get("word_unanchored", False), **revision_info(row)))
        return doc

    def save(self, path):
        write_atomic(path, json.dumps(self.serialize(), ensure_ascii=False, indent=2) + "\n")


def valid_string(value):
    return isinstance(value, str) and "\x00" not in value and not any(
        "\ud800" <= char <= "\udfff" for char in value
    )


def load_plain(path):
    raw = path.read_bytes()
    encoding = "utf-8-sig"
    if raw.startswith((codecs.BOM_UTF32_LE, codecs.BOM_UTF32_BE)):
        encoding = "utf-32"
    elif raw.startswith((codecs.BOM_UTF16_LE, codecs.BOM_UTF16_BE)):
        encoding = "utf-16"
    try:
        text = raw.decode(encoding)
    except UnicodeDecodeError:
        if encoding != "utf-8-sig" or raw.startswith(codecs.BOM_UTF8):
            raise
        encoding = "gb18030"
        text = raw.decode(encoding)
    if not valid_string(text):
        raise ValueError("文本包含无法编辑的字符。")
    return Document(normalize(text)), encoding


def write_atomic(path, content: str | bytes):
    if isinstance(content, str):
        content = content.encode("utf-8")
    path = Path(path)
    fd, temp_name = tempfile.mkstemp(prefix=".inline-review-", suffix=".tmp", dir=path.parent)
    try:
        with os.fdopen(fd, "wb") as stream:
            stream.write(content)
            stream.flush()
            os.fsync(stream.fileno())
        os.replace(temp_name, path)
    finally:
        Path(temp_name).unlink(missing_ok=True)

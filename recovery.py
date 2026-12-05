"""Local recovery drafts and a copy of the preceding explicit save."""

import json
from hashlib import sha256
from pathlib import Path
from uuid import uuid4

from model import Document, write_atomic


DRAFT_SUFFIX = ".draft.json"


def backup_path(path):
    return path.with_suffix(path.suffix + ".bak")


def save_with_backup(path, project):
    data = (json.dumps(project, ensure_ascii=False, indent=2) + "\n").encode("utf-8")
    try:
        previous = path.read_bytes()
    except FileNotFoundError:
        previous = None
    if previous == data:
        return
    if previous is not None:
        write_atomic(backup_path(path), previous)
    write_atomic(path, data)


class Recovery:
    def __init__(self, folder):
        self.folder = folder
        self.identifier = uuid4().hex + DRAFT_SUFFIX
        self.path = folder / self.identifier

    @staticmethod
    def filename_stem(name):
        stem = Path(name).stem
        return "".join(char if char.isalnum() or char in " -_" else "_" for char in stem)[:40]

    def write(self, name, project):
        self.folder.mkdir(parents=True, exist_ok=True)
        if self.path.name == self.identifier:
            self.path = self.folder / (self.filename_stem(name) + "-" + self.identifier)
        write_atomic(self.path, json.dumps({"name": name, "project": project}, ensure_ascii=False))

    @property
    def checkpoints(self):
        return self.folder / "BeforeApply"

    def before_apply(self, name, path, document):
        self.checkpoints.mkdir(parents=True, exist_ok=True)
        identity = str(path.resolve()) if path else self.identifier
        key = sha256(identity.encode("utf-8")).hexdigest()[:16]
        target = self.checkpoints / (self.filename_stem(name) + "-" + key + ".ireview")
        document.save(target)

    def clear(self):
        self.path.unlink(missing_ok=True)
        self.path.with_suffix(".consumed").unlink(missing_ok=True)

    def drafts(self):
        drafts = []
        for path in self.folder.glob("*" + DRAFT_SUFFIX):
            if path == self.path:
                continue
            mark = path.with_suffix(".consumed")
            try:
                if mark.is_file() and mark.read_text(encoding="ascii") == sha256(path.read_bytes()).hexdigest():
                    continue
            except (OSError, UnicodeError):
                pass
            drafts.append(path)
        return drafts

    @staticmethod
    def retire(path, fingerprint):
        # Keep the source draft intact in case it belongs to another running window.
        write_atomic(path.with_suffix(".consumed"), fingerprint)

    @staticmethod
    def load(path):
        raw = path.read_bytes()
        saved = json.loads(raw)
        if not isinstance(saved, dict) or not isinstance(saved.get("name"), str):
            raise ValueError("恢复草稿格式不正确。")
        return Document.deserialize(saved.get("project")), Path(saved["name"]).name or "未命名", sha256(raw).hexdigest()

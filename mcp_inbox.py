"""Keep MCP submissions separate from saved review projects."""

from datetime import datetime, timezone
from hashlib import sha256
import json
import os
from pathlib import Path

from agent_api import FORMAT, prepare_suggestions
from model import Document, write_atomic


INBOX_DIR = Path(os.environ.get("LOCALAPPDATA") or Path.home() / ".local" / "share") / "InlineReview" / "MCP Inbox"


def project_inbox(root, project):
    key = sha256(os.path.normcase(str(project.resolve())).encode("utf-8")).hexdigest()
    return root / key


def batch_id(batch):
    encoded = json.dumps(batch, ensure_ascii=True, sort_keys=True, separators=(",", ":"))
    return sha256(encoded.encode("ascii")).hexdigest()


def queue_suggestions(root, project, base, author, suggestions):
    batch = {"format": FORMAT, "base": base, "author": author, "suggestions": suggestions}
    _, author_label, count = prepare_suggestions(Document.load(project), batch)
    folder = project_inbox(root, project)
    identifier = batch_id(batch)
    path = folder / f"{identifier}.json"
    if not path.is_file():
        folder.mkdir(parents=True, exist_ok=True)
        record = {"submitted_at": datetime.now(timezone.utc).isoformat(timespec="seconds"), "batch": batch}
        write_atomic(path, json.dumps(record, ensure_ascii=False))
    return {"batch_id": identifier, "status": "pending", "author": author_label, "suggestions": count}


def pending_batches(root, project, imported):
    batches = []
    for path in project_inbox(root, project).glob("*.json"):
        if path.stem in imported:
            continue
        try:
            record = json.loads(path.read_text(encoding="utf-8"))
            batch = record["batch"]
            author, entries = batch["author"], batch["suggestions"]
            instant = datetime.fromisoformat(record["submitted_at"])
            if (path.stem == batch_id(batch) and batch.get("format") == FORMAT and isinstance(batch.get("base"), str)
                    and isinstance(author, str) and isinstance(entries, list) and instant.utcoffset() is not None):
                batches.append((instant, path.stem, batch))
        except (KeyError, TypeError, ValueError, OSError, RecursionError):
            continue
    return sorted(batches, key=lambda entry: entry[:2], reverse=True)

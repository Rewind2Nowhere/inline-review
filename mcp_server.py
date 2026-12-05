"""Serve the local review inbox over MCP stdio."""

import json
from pathlib import Path
import sys

from agent_api import inspect_project
from mcp_inbox import INBOX_DIR, queue_suggestions
from model import Document, valid_string


PROTOCOLS = ("2025-11-25", "2025-06-18", "2025-03-26", "2024-11-05")
PATH = {"type": "string", "description": "Absolute path of the saved local .ireview project."}
SUGGESTION = {
    "type": "object",
    "properties": {
        "start": {"type": "integer", "minimum": 0},
        "end": {"type": "integer", "minimum": 1},
        "original": {"type": "string", "description": "Exact text at the half-open character offsets."},
        "note": {"type": "string"},
        "proposal": {"type": "string"},
        "delete_empty": {"type": "boolean"},
        "parent": {"type": "string", "description": "Parent review ID for offsets in its active proposal."},
        "review_id": {"type": "string", "description": "ID to disambiguate reviews at the same range."},
    },
    "required": ["start", "end", "original"],
    "additionalProperties": False,
}
TOOLS = [
    {
        "name": "read_reviews",
        "description": "Read the manuscript, active review branches and revision token from a saved .ireview project.",
        "inputSchema": {"type": "object", "properties": {"path": PATH},
                        "required": ["path"], "additionalProperties": False},
        "annotations": {"readOnlyHint": True, "openWorldHint": False},
    },
    {
        "name": "submit_suggestions",
        "description": "Queue review suggestions for the editor's MCP inbox. Does not change the project or apply any proposal.",
        "inputSchema": {
            "type": "object",
            "properties": {"path": PATH, "base": {"type": "string", "description": "Token returned by read_reviews."},
                           "author": {"type": "string", "maxLength": 32},
                           "suggestions": {"type": "array", "minItems": 1, "items": SUGGESTION}},
            "required": ["path", "base", "author", "suggestions"],
            "additionalProperties": False,
        },
        "annotations": {"destructiveHint": False, "idempotentHint": True, "openWorldHint": False},
    },
]
ARGUMENTS = {tool["name"]: set(tool["inputSchema"]["required"]) for tool in TOOLS}


def project_path(value):
    if not valid_string(value):
        raise ValueError("请提供已保存的本机 .ireview 文件路径。")
    path = Path(value)
    if not path.is_absolute() or path.drive.startswith("\\\\") or path.suffix.lower() != ".ireview":
        raise ValueError("请提供已保存的本机 .ireview 文件的绝对路径。")
    resolved = path.resolve(strict=True)
    if resolved.drive.startswith("\\\\") or resolved.suffix.lower() != ".ireview" or not resolved.is_file():
        raise ValueError("路径未指向本机 .ireview 文件。")
    return resolved


def call_tool(name, args, inbox):
    try:
        if not isinstance(name, str) or name not in ARGUMENTS:
            raise ValueError("未知的 MCP 工具。")
        if not isinstance(args, dict) or set(args) != ARGUMENTS[name]:
            raise ValueError("请按工具定义填写参数。")
        path = project_path(args["path"])
        if name == "read_reviews":
            result = inspect_project(Document.load(path))
        else:
            result = queue_suggestions(inbox, path, args["base"], args["author"], args["suggestions"])
        return {"content": [{"type": "text", "text": json.dumps(result, ensure_ascii=False)}]}
    except (OSError, ValueError, RecursionError) as exc:
        return {"content": [{"type": "text", "text": str(exc)}], "isError": True}


def error(identifier, code, message):
    return {"jsonrpc": "2.0", "id": identifier, "error": {"code": code, "message": message}}


def serve(source, output, inbox=INBOX_DIR):
    initialized = False
    for line in source:
        try:
            message = json.loads(line)
        except (ValueError, RecursionError):
            response = error(None, -32700, "Parse error")
        else:
            response, initialized = dispatch(message, initialized, inbox)
        if response is not None:
            output.write(json.dumps(response, ensure_ascii=True, separators=(",", ":")).encode("ascii") + b"\n")
            output.flush()


def dispatch(message, initialized, inbox):
    if (not isinstance(message, dict) or message.get("jsonrpc") != "2.0"
            or not isinstance(message.get("method"), str)):
        return error(None, -32600, "Invalid request"), initialized
    if "id" not in message:
        return None, initialized
    identifier = message["id"]
    if type(identifier) not in (int, str):
        return error(None, -32600, "Invalid request ID"), initialized
    method = message["method"]
    params = message.get("params", {})
    if not isinstance(params, dict):
        return error(identifier, -32602, "Invalid params"), initialized
    if method == "initialize":
        requested = params.get("protocolVersion")
        protocol = requested if requested in PROTOCOLS else PROTOCOLS[0]
        result = {"protocolVersion": protocol, "capabilities": {"tools": {}},
                  "serverInfo": {"name": "inline-review", "version": "1.0.0"}}
        initialized = True
    elif method == "ping":
        result = {}
    elif not initialized:
        return error(identifier, -32002, "Server not initialized"), initialized
    elif method == "tools/list":
        result = {"tools": TOOLS}
    elif method == "tools/call":
        result = call_tool(params.get("name"), params.get("arguments"), inbox)
    else:
        return error(identifier, -32601, "Method not found"), initialized
    return {"jsonrpc": "2.0", "id": identifier, "result": result}, initialized


if __name__ == "__main__":
    serve(sys.stdin.buffer, sys.stdout.buffer)

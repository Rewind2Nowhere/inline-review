"""Local desktop editor for inline manuscript reviews."""

from copy import deepcopy
from collections import Counter, defaultdict
from bisect import bisect_left, bisect_right
from dataclasses import dataclass, field, replace
import json
import os
from pathlib import Path
import re
import unicodedata
import sys
from time import monotonic
import tkinter as tk
from tkinter import filedialog, messagebox, simpledialog, ttk
from tkinter.font import Font, families

from agent_api import inspect_project, prepare_suggestions, project_token
from mcp_inbox import INBOX_DIR, pending_batches
from model import Document, Review, current_revision, load_plain, normalize, valid_string, version_number, versions_of, write_atomic
from paper_menu import PaperMenu
from recovery import DRAFT_SUFFIX, Recovery, save_with_backup
from word_io import export_docx, load_docx
from history_ui import open_history, timestamp_label


TITLE = "行间批注"
PROJECT = ".ireview"
HERE = Path(__file__).resolve().parent
PROFILE_DIR = Path(os.environ.get("LOCALAPPDATA") or Path.home() / ".local" / "share") / "InlineReview"
FROZEN = getattr(sys, "frozen", False)
SETTINGS_DIR = PROFILE_DIR / "Settings" if FROZEN else HERE
FONT_SETTINGS = SETTINGS_DIR / "字体设置.json"
AUTHOR_SETTINGS = SETTINGS_DIR / "用户设置.json"
VERSION_SETTINGS = SETTINGS_DIR / "版本设置.json"
RECOVERY_DIR = PROFILE_DIR / "Recovery"
FONT = "Microsoft YaHei UI"
SERIF = "SimSun"
LATIN = re.compile(r"[\x20-\x7e\u00a0-\u024f\u1e00-\u1eff][\x20-\x7e\u00a0-\u024f\u0300-\u036f\u1e00-\u1eff]*")
TYPE_LAYOUT = (("body_size", "正文字号（磅）", 15, 9, 36),
               ("annotation_size", "批注字号（磅）", 11, 8, 30),
               ("line_spacing", "额外行距（像素）", 0, 0, 28))
INK = "#352a20"
MUTED = "#6d665d"
ACCENT = "#9a322a"
PAPER = "#fff4d8"
CANVAS = "#ede0c3"
CARD = "#f6e8cb"
LINE = "#c7aa7c"
REASONS = {"applied": "已应用", "covered": "随外层替换归档",
           "anchor-edited": "锚点被正文编辑移除", "dismissed": "已归档"}
FILE_TYPES = [("行间批注项目", "*.ireview"), ("纯文本", "*.txt"), ("Markdown", "*.md")]
WORD_FILE_TYPE = ("Word 文档", "*.docx")
BODY_GAP = 2


def style_latin(widget, index, value, tag):
    ranges = [f"{index} + {offset} chars" for run in LATIN.finditer(value) for offset in run.span()]
    if ranges:
        widget.tag_add(tag, *ranges)


def measure_mixed(value, chinese, latin):
    width = end = 0
    for run in LATIN.finditer(value):
        width += chinese.measure(value[end:run.start()]) + latin.measure(run.group())
        end = run.end()
    return width + chinese.measure(value[end:])


def line_spacing_options(gap):
    # Tk puts the odd pixel of spacing2 above a wrapped row.
    return {"spacing1": (gap + 1) // 2, "spacing2": gap, "spacing3": gap // 2}


def save_local_settings(path, value):
    path.parent.mkdir(parents=True, exist_ok=True)
    write_atomic(path, json.dumps(value, ensure_ascii=False, indent=2) + "\n")


def space_body_rows(widget, first, last, fonts, extra):
    """Give body rows a common height while retaining both selected fonts."""
    metrics = [(font.metrics("ascent"), font.metrics("descent")) for font in fonts]
    target = max(ascent for ascent, _ in metrics) + max(descent for _, descent in metrics)
    chinese_gap = BODY_GAP + extra + target - sum(metrics[0])
    gaps = defaultdict(list)
    first, last = widget.index(first), widget.index(last)
    start_line = int(first.split(".")[0])
    plain_start = first
    for line, paragraph in enumerate(widget.get(first, last).split("\n"), start=start_line):
        if not LATIN.search(paragraph):
            continue
        index = f"{line}.0"
        if plain_start != index:
            gaps[chinese_gap].extend((plain_start, index))
        plain_start = f"{line + 1}.0"
        while int(index.split(".")[0]) == line and widget.compare(index, "<=", last):
            stop = widget.index(f"{index} +1 display lines display linestart")
            if widget.compare(stop, "<=", index):
                stop = widget.index("end")
            value = widget.get(index, stop)
            latin = sum(match.end() - match.start() for match in LATIN.finditer(value))
            height = sum(metrics[0]) if not latin else (sum(metrics[1]) if latin == len(value) else target)
            gaps[BODY_GAP + extra + target - height].extend((index, f"{index} +1 chars"))
            index = stop
            if widget.compare(index, "==", "end"):
                break
    if widget.compare(plain_start, "<=", last):
        gaps[chinese_gap].extend((plain_start, f"{last} +1 chars"))
    for gap, ranges in gaps.items():
        tag = f"body_spacing_{gap}"
        widget.tag_configure(tag, **line_spacing_options(gap))
        widget.tag_add(tag, *ranges)


@dataclass
class PreviewCell:
    review: Review
    x: int
    start: int
    value: str
    ellipsis: bool


@dataclass
class PreviewRow:
    kind: str
    cells: list[PreviewCell]
    children: list["PreviewRow"] = field(default_factory=list)


class Body(tk.Text):
    """Project manuscript and annotations into one selectable text surface."""

    def __init__(self, parent, app):
        super().__init__(parent, wrap="char", borderwidth=0, highlightthickness=0,
                         padx=22, pady=29, undo=False,
                         bg=PAPER, fg=INK, insertbackground=ACCENT,
                         selectbackground="#e2c69a", selectforeground=INK,
                         inactiveselectbackground="#ead6b2", exportselection=False,
                         font=app.writing_fonts[15][0], **line_spacing_options(BODY_GAP + app.type_layout["line_spacing"]))
        self.app = app
        self.slots = []
        self.slot_artifacts = {}
        self.runs = []
        self.ellipses = {}
        self.hovered_ellipsis = None
        self.hover_bbox = None
        self.hover_job = None
        self.hover_popup = None
        self.hover_text = None
        self.resize_job = None
        self.layout_width = 0
        self.annotation_font, self.annotation_latin = app.writing_fonts[11]
        self.native = self._w + "_native"
        self.tk.call("rename", self._w, self.native)
        self.tk.createcommand(self._w, self.command)
        self.tag_configure("note", foreground=MUTED, font=self.annotation_font)
        self.tag_configure("proposal", foreground=ACCENT, font=self.annotation_font)
        self.tag_configure("review", underline=True, underlinefg=ACCENT)
        self.tag_configure("current", background="#f4dfbb")
        self.tag_configure("latin_body", font=app.writing_fonts[15][1])
        self.tag_configure("latin_annotation", font=self.annotation_latin)
        self.tag_raise("sel")
        self.bind("<<Copy>>", self.copy)
        self.bind("<<Cut>>", self.cut)
        self.bind("<<Paste>>", self.paste)
        self.bind("<Control-a>", self.select_all)
        self.bind("<Button-3>", self.context)
        self.bind("<Configure>", self.resize_rows)
        self.bind("<Double-Button-1>", self.open_annotation)
        self.bind("<Motion>", self.track_ellipsis)
        self.bind("<Leave>", self.dismiss_hover)
        self.bind("<FocusOut>", self.dismiss_hover)
        self.bind("<ButtonPress>", self.dismiss_hover, add=True)
        self.bind("<MouseWheel>", self.scroll_hover)

    def raw(self, *args):
        return self.tk.call(self.native, *args)

    def destroy(self):
        self.dismiss_hover()
        if self.resize_job is not None:
            self.after_cancel(self.resize_job)
        super().destroy()
        self.tk.deletecommand(self._w)

    def source(self, index):
        index = self.index(index)
        if self.compare(index, ">", "end-1c"):
            index = self.index("end-1c")
        left, right = 0, len(self.slots)
        while left < right:
            mid = (left + right) // 2
            if self.compare(index, "<", self.slots[mid][1]):
                right = mid
            else:
                left = mid + 1
        base, origin = 0, "1.0"
        if left:
            slot, _, after = self.slots[left - 1]
            if self.compare(index, "<=", after):
                return slot
            base, origin = slot, after
        return base + len(self.get(origin, index))

    def display(self, offset, side="right"):
        base, origin = 0, "1.0"
        position = self.slot_position(offset, include_equal=side != "left")
        if position:
            base, _, origin = self.slots[position - 1]
        return self.index(f"{origin} + {offset - base} chars")

    def slot_position(self, offset, *, include_equal=False):
        search = bisect_right if include_equal else bisect_left
        return search(self.slots, offset, key=lambda slot: slot[0])

    def selection(self):
        ranges = self.tag_ranges("sel")
        if ranges:
            return self.source(ranges[0]), self.source(ranges[-1])
        offset = self.source("insert")
        return offset, offset

    def command(self, operation, *args):
        if operation not in ("insert", "delete", "replace") or not args:
            result = self.raw(operation, *args)
            if operation == "mark" and args[:2] == ("set", "insert"):
                self.app.update_caret_actions()
            return result
        first = self.source(args[0])
        if operation in ("insert", "replace") and self.inside_annotation(args[0]):
            return ""
        last = first
        content = ""
        if operation == "insert":
            content = "".join(args[1::2])
        elif operation == "replace":
            last = max(first, self.source(args[1]))
            content = "".join(args[2::2])
        elif len(args) <= 2:
            last = max(first, self.source(args[1] if len(args) == 2 else f"{args[0]} +1 chars"))
            if first == last and any(first == row[0] for row in self.slots) and not self.tag_ranges("sel"):
                # Allow normal Backspace/Delete at the display-only card boundary.
                caret = self.index("insert")
                if self.inside_annotation(caret):
                    return ""
                if self.compare(args[0], "<", caret):
                    first = max(0, first - 1)
                else:
                    last = min(len(self.app.doc.text), last + 1)
        else:
            spans = [(self.source(args[i]), self.source(args[i + 1] if i + 1 < len(args)
                                                        else f"{args[i]} +1 chars"))
                     for i in range(0, len(args), 2)]
            self.app.edit_body(spans, "", "body")
            return ""
        self.app.edit_body([(first, last)], content, "body")
        return ""

    def show(self, caret=0, top=0, reveal=None):
        self.dismiss_hover()
        for mark in self.mark_names():
            if mark.startswith("proj_"):
                self.mark_unset(mark)
        for tag in self.tag_names():
            if tag.startswith(("preview_row_", "ellipsis_", "run_")):
                self.tag_delete(tag)
        self.raw("delete", "1.0", "end")
        self.slots.clear()
        self.slot_artifacts.clear()
        self.runs.clear()
        self.ellipses.clear()
        text = self.app.doc.text
        self.raw("insert", "1.0", text)
        style_latin(self, "1.0", text, "latin_body")
        self.space_rows()
        self.layout_width = self.winfo_width()
        self.preview_serial = 0
        self.insert_previews(self.app.doc.tree())
        self.paint_reviews()
        self.mark_set("insert", self.display(caret))
        self.yview(self.display(top))
        if reveal == "card":
            self.see(self.display(caret, "left"))
        elif reveal == "caret":
            self.see("insert")

    def preview_name(self, prefix):
        self.preview_serial += 1
        return f"{prefix}_{self.preview_serial}"

    def space_rows(self, first="1.0", last="end-1c"):
        space_body_rows(self, first, last, self.app.writing_fonts[15], self.app.type_layout["line_spacing"])

    def insert_previews(self, reviews):
        text = self.app.doc.text
        rows = defaultdict(list)
        for review, parent, _ in reviews:
            if (parent is not None and review.id not in self.app.visible_legacy) or review.id in self.app.hidden_roots:
                continue
            index = review.start
            while index < review.end:
                anchor = self.display(index)
                start = self.index(f"{anchor} display linestart")
                x = int(self.raw("count", "-xpixels", start, anchor) or 0)
                next_row = self.source(self.index(f"{anchor} +1 display lines display linestart"))
                next_row = max(index + 1, next_row)
                slot = next_row - int(text[next_row - 1] == "\n")
                rows[slot].append((review, x))
                index = next_row
        planned = self.plan_preview_rows(rows)
        for offset, items in sorted(planned.items(), reverse=True):
            if not items:
                continue
            location = self.display(offset, "left")
            before, after = self.preview_name("proj_before"), self.preview_name("proj_after")
            tags, run_marks = self.slot_artifacts[before] = ([], [])
            self.mark_set(before, location)
            self.mark_gravity(before, "left")
            self.mark_set(after, location)
            self.mark_gravity(after, "right")
            for item in items:
                self.render_preview_row(after, item, tags, run_marks)
            if offset == len(text) or text[offset] != "\n":
                self.raw("insert", after, "\n", ())
            self.slots.insert(self.slot_position(offset), (offset, before, after))

    def replace_paragraph_projection(self, left, old_right, right, caret):
        self.dismiss_hover()
        begin, end = self.display(left, "left"), self.display(old_right)
        first_slot = self.slot_position(left)
        last_slot = self.slot_position(old_right, include_equal=True)
        removed_runs = set()
        for _, before, after in self.slots[first_slot:last_slot]:
            tags, run_marks = self.slot_artifacts.pop(before)
            removed_runs.update(run_marks)
            self.mark_unset(before, after, *run_marks)
            self.tag_delete(*tags)
            for tag in tags:
                self.ellipses.pop(tag, None)
        self.runs = [run for run in self.runs if run[3] not in removed_runs]
        delta = right - old_right
        self.slots[first_slot:] = [(offset + delta, before, after) for offset, before, after in self.slots[last_slot:]]
        text = self.app.doc.text[left:right]
        self.raw("replace", begin, end, text, ())
        style_latin(self, begin, text, "latin_body")
        self.space_rows(begin, self.display(right, "left"))
        reviews = [row for row in self.app.doc.tree() if left <= row[0].start < row[0].end <= right]
        self.insert_previews(reviews)
        for review, parent, _ in reviews:
            self.paint_review(review, parent)
        self.tag_remove("sel", "1.0", "end")
        self.mark_set("insert", self.display(caret))
        self.see("insert")

    def paint_reviews(self):
        for tag in self.tag_names():
            if tag.startswith("body_target_"):
                self.tag_delete(tag)
        if not self.slots:
            for tag in ("review", "current"):
                self.tag_remove(tag, "1.0", "end")
        for review, parent, _ in self.app.doc.tree():
            self.paint_review(review, parent)

    def paint_review(self, review, parent):
        if parent is not None and review.id not in self.app.visible_legacy:
            return
        start = self.display(review.start)
        tags = ("review", f"body_target_{review.id}")
        if self.app.active == review.id:
            tags += ("current",)
        for _, before, after in self.slots[self.slot_position(review.start, include_equal=True):self.slot_position(review.end)]:
            for tag in tags:
                self.tag_add(tag, start, before)
            start = after
        for tag in tags:
            self.tag_add(tag, start, self.display(review.end, "left"))

    def annotation_width(self, value):
        return measure_mixed(value, self.annotation_font, self.annotation_latin)

    def fitting_end(self, value, start, stop, width):
        left, right = start, stop
        while left < right:
            middle = (left + right + 1) // 2
            if self.annotation_width(value[start:middle]) <= width:
                left = middle
            else:
                right = middle - 1
        while start < left < stop and (unicodedata.combining(value[left]) or value[left] in "\ufe0f\u200d"
                                       or value[left - 1] == "\u200d"):
            left -= 1
        return left

    def plan_preview_rows(self, groups):
        """Lay out each annotation field across its available underlined rows."""
        result = {}
        remaining = Counter(review.id for anchors in groups.values() for review, _ in anchors)
        offsets = defaultdict(int)
        next_level = {}
        host_rows = []
        unit = self.annotation_font.measure("字")
        ellipsis_width = max(1, self.annotation_font.measure("…"))
        gap = max(6, unit // 2)
        margin = 2 * self.app.writing_fonts[15][0].measure("字")
        edge = max(ellipsis_width, self.layout_width - 2 * int(self.cget("padx")) - margin - 3)

        for key, anchors in sorted(groups.items()):
            rows = result[key] = []
            lanes = []
            for review, x in sorted(anchors, key=lambda item: item[1]):
                x = max(0, min(x, edge - ellipsis_width))
                lane = next((lane for lane in lanes if x >= lane[-1][1] + ellipsis_width + gap), None)
                if lane is None:
                    lane = []
                    lanes.append(lane)
                lane.append((review, x))
                remaining[review.id] -= 1

            for lane in lanes:
                cells = {"note": [], "proposal": []}
                for position, (review, x) in enumerate(lane):
                    limit = lane[position + 1][1] - gap if position + 1 < len(lane) else edge
                    values = {"note": ("〔待复核〕 " if review.needs_review else "") + review.note,
                              "proposal": review.proposal or ("〔删除〕" if review.delete_empty else "")}
                    for kind, value in values.items():
                        value = value.replace("\t", " ")
                        identity = review.id, kind
                        start = offsets[identity]
                        while start < len(value) and value[start] == "\n":
                            start += 1
                        if start == len(value):
                            continue
                        line_end = value.find("\n", start)
                        stop = line_end if line_end >= 0 else len(value)
                        end = self.fitting_end(value, start, stop, limit - x)
                        next_start = end + int(end == line_end)
                        ellipsis = next_start < len(value) and not remaining[review.id]
                        if ellipsis:
                            end = self.fitting_end(value, start, stop, limit - x - ellipsis_width)
                        offsets[identity] = len(value) if ellipsis else next_start
                        if end > start or ellipsis:
                            cells[kind].append(PreviewCell(review, x, start, value[start:end], ellipsis))
                for kind, items in cells.items():
                    if not items:
                        continue
                    row = PreviewRow(kind, items)
                    rows.append(row)
                    if kind == "proposal":
                        anchors = [(child, cell.x + self.annotation_width(cell.value[:start - cell.start]))
                                   for cell in items for child, start, _ in self.children_on_cell(cell)
                                   if child.id in self.app.expanded]
                        if anchors:
                            next_level[len(host_rows)] = anchors
                            host_rows.append(row)
        if next_level:
            for key, rows in self.plan_preview_rows(next_level).items():
                host_rows[key].children = rows
        return result

    def children_on_cell(self, cell):
        if not cell.review.draft or not cell.value or not cell.review.proposal:
            return
        right = cell.start + len(cell.value)
        for child, parent, _ in cell.review.draft.tree():
            if (parent is None or child.id in self.app.visible_legacy) and child.start < right and child.end > cell.start:
                yield child, max(cell.start, child.start), min(right, child.end)

    def render_preview_row(self, at, row, block_tags, run_marks):
        self.raw("insert", at, "\n", ())
        line = self.index(at)
        tag = self.preview_name("preview_row")
        block_tags.append(tag)
        self.tag_configure(tag, tabs=tuple(cell.x for cell in row.cells if cell.x), tabstyle="wordprocessor",
                           wrap="none", spacing1=0, spacing2=0, spacing3=1)
        for cell in row.cells:
            if cell.x:
                self.raw("insert", at, "\t", (row.kind,))
            tags = (row.kind, f"review_{cell.review.id}")
            index = self.index(at)
            if row.kind == "proposal" and cell.review.proposal and cell.value:
                mark, run = self.preview_name("proj_run"), self.preview_name("run")
                block_tags.append(run)
                run_marks.append(mark)
                self.mark_set(mark, at)
                self.mark_gravity(mark, "left")
                self.raw("insert", at, cell.value, (*tags, run))
                self.runs.append((cell.review, cell.start, cell.start + len(cell.value), mark, run))
                for child, start, end in self.children_on_cell(cell):
                    begin, stop = f"{mark} +{start - cell.start} chars", f"{mark} +{end - cell.start} chars"
                    self.tag_add("review", begin, stop)
                    self.tag_add(f"target_{child.id}", begin, stop)
                    if child.id == self.app.active:
                        self.tag_add("current", begin, stop)
            else:
                self.raw("insert", at, cell.value, tags)
            style_latin(self, index, cell.value, "latin_annotation")
            if cell.ellipsis:
                marker = self.preview_name("ellipsis")
                block_tags.append(marker)
                self.ellipses[marker] = (row.kind, cell.review)
                self.raw("insert", at, "…", (*tags, marker))
        self.tag_add(tag, line, at)
        for child in row.children:
            self.render_preview_row(at, child, block_tags, run_marks)

    def resize_rows(self, event):
        if event.width == self.layout_width or not self.app.doc.text:
            return
        if self.resize_job is not None:
            self.after_cancel(self.resize_job)
        def redraw():
            self.resize_job = None
            self.app.redraw()
        self.resize_job = self.after(90, redraw)

    def proposal_selection(self):
        ranges = self.tag_ranges("sel")
        if not ranges:
            return None
        bounds = []
        endpoints = set()
        for review, left, right, mark, tag in self.runs:
            begin, end = self.tag_ranges(tag)
            for number, index in enumerate((ranges[0], ranges[-1])):
                if self.compare(begin, "<=", index) and self.compare(index, "<=", end):
                    endpoints.add((number, review.id))
            if self.compare(ranges[0], "<", end) and self.compare(ranges[-1], ">", begin):
                start = ranges[0] if self.compare(ranges[0], ">", begin) else begin
                stop = ranges[-1] if self.compare(ranges[-1], "<", end) else end
                bounds.append((review, left + len(self.get(mark, start)), left + len(self.get(mark, stop))))
        if bounds and (0, bounds[0][0].id) in endpoints and (1, bounds[0][0].id) in endpoints:
            review = bounds[0][0]
            bounds = [(item, left, right) for item, left, right in bounds if item is review]
            return review, min(left for _, left, _ in bounds), max(right for _, _, right in bounds)
        return None

    def inside_annotation(self, index):
        return any(self.compare(before, "<", index) and self.compare(index, "<", after)
                   for _, before, after in self.slots)

    def pointer_tags(self, event):
        index = self.index(f"@{event.x},{event.y}")
        bbox = self.bbox(index)
        if not bbox or not (bbox[0] <= event.x < bbox[0] + bbox[2] and bbox[1] <= event.y < bbox[1] + bbox[3]):
            return ()
        return self.tag_names(index)

    def track_ellipsis(self, event):
        marker = next((tag for tag in self.pointer_tags(event) if tag in self.ellipses), None)
        if marker == self.hovered_ellipsis:
            return
        self.dismiss_hover()
        if marker:
            self.hovered_ellipsis = marker
            self.hover_bbox = self.bbox(self.tag_ranges(marker)[0])
            self.hover_job = self.after(250, self.show_hover, marker, event.x_root, event.y_root)

    def dismiss_moved_hover(self):
        if self.hovered_ellipsis:
            ranges = self.tag_ranges(self.hovered_ellipsis)
            if not ranges or self.bbox(ranges[0]) != self.hover_bbox:
                self.dismiss_hover()

    def dismiss_hover(self, _event=None):
        self.hovered_ellipsis = None
        self.hover_bbox = None
        if self.hover_job is not None:
            self.after_cancel(self.hover_job)
            self.hover_job = None
        if self.hover_popup is not None:
            self.hover_popup.destroy()
            self.hover_popup = None
            self.hover_text = None

    def show_hover(self, marker, x, y):
        self.hover_job = None
        if marker != self.hovered_ellipsis or marker not in self.ellipses:
            return
        kind, review = self.ellipses[marker]
        value = review.note if kind == "note" else review.proposal
        if kind == "note" and review.needs_review:
            value = "〔待复核〕 " + value
        elif kind == "proposal" and review.delete_empty and not value:
            value = "〔删除原文〕"
        popup = self.hover_popup = tk.Toplevel(self, takefocus=False)
        popup.withdraw()
        popup.overrideredirect(True)
        popup.attributes("-topmost", True)
        screen_w, screen_h = self.winfo_screenwidth(), self.winfo_screenheight()
        width = min(560, screen_w - 24)
        rows = min(11, max(2, sum(1 + self.annotation_width(line[:240]) // max(1, width - 54)
                                  for line in value.split("\n", 11))))
        frame = tk.Frame(popup, bg=PAPER, highlightthickness=1, highlightbackground=LINE)
        frame.pack(fill="both", expand=True)
        heading, color = ("批注全文", MUTED) if kind == "note" else ("修改全文", ACCENT)
        author = review.author or "未署名"
        tk.Label(frame, text=f"{heading} · {author} · {timestamp_label(review.timestamp)}", bg=CARD, fg=color,
                 padx=12, pady=4, anchor="w").pack(fill="x")
        text = self.hover_text = tk.Text(frame, wrap="char", bg=PAPER, fg=color, height=rows,
                                        font=self.annotation_font, relief="flat", padx=11, pady=7, takefocus=False)
        text.pack(fill="both", expand=True)
        text.tag_configure("latin", font=self.annotation_latin)
        text.insert("1.0", value)
        style_latin(text, "1.0", value, "latin")
        text.configure(state="disabled")
        popup.update_idletasks()
        if self.hover_popup is not popup:
            return
        height = min(popup.winfo_reqheight(), max(90, screen_h // 2 - 20))
        left = max(6, min(x + 12, screen_w - width - 8))
        top = y + 18 if y + 18 + height <= screen_h - 8 else max(6, y - height - 12)
        popup.geometry(f"{width}x{height}+{left}+{top}")
        popup.deiconify()

    def scroll_hover(self, event):
        if self.hover_text is not None and self.hovered_ellipsis in self.pointer_tags(event):
            self.hover_text.yview_scroll(-3 if event.delta > 0 else 3, "units")
            return "break"

    def caret_review_id(self):
        index = self.index("insert")
        tags = self.tag_names(index)
        if not tags or not any(tag.startswith("review_") for tag in tags):
            if "review" not in tags and self.compare(index, "==", f"{index} lineend") and self.compare(index, ">", f"{index} linestart"):
                tags = self.tag_names(f"{index} -1 chars")
        return self.text_review_id(tags)

    @staticmethod
    def text_review_id(tags):
        if "review" in tags:
            return None
        candidates = [tag[7:] for tag in tags if tag.startswith("review_")]
        return candidates[0] if len(candidates) == 1 else None

    def open_annotation(self, event):
        self.dismiss_hover()
        tags = self.pointer_tags(event)
        for prefix in ("body_target_", "target_"):
            targets = [tag[len(prefix):] for tag in tags if tag.startswith(prefix)]
            if targets:
                self.app.choose_underlined_review(targets, event, root=prefix == "body_target_")
                return "break"
        target = self.text_review_id(tags)
        if target:
            self.app.activate(target, focus_note=True)
            return "break"

    def copy(self, _event=None):
        proposal = self.proposal_selection()
        if proposal:
            item, start, end = proposal
            self.clipboard_clear()
            self.clipboard_append(item.proposal[start:end])
            return "break"
        start, end = self.selection()
        if start < end:
            self.clipboard_clear()
            self.clipboard_append(self.app.doc.text[start:end])
        return "break"

    def cut(self, _event=None):
        if self.proposal_selection():
            return "break"
        start, end = self.selection()
        if start < end:
            self.copy()
            self.app.edit_body([(start, end)], "", "cut")
        return "break"

    def paste(self, _event=None):
        if self.inside_annotation("insert") or self.proposal_selection():
            return "break"
        try:
            text = self.clipboard_get()
        except tk.TclError:
            return "break"
        self.app.edit_body([self.selection()], text, "paste")
        return "break"

    def select_all(self, _event=None):
        self.tag_remove("sel", "1.0", "end")
        self.tag_add("sel", "1.0", "end-1c")
        self.mark_set("insert", "end-1c")
        return "break"

    def context(self, event):
        menu = PaperMenu(self)
        target = self.text_review_id(self.pointer_tags(event))
        menu.add_command(label="新增批注", command=self.app.add_review)
        self.add_target_action(menu, "打开此处批注", target, lambda item: self.app.activate(item, focus_note=True))
        self.add_target_action(menu, "查看此处版本", target, lambda item: open_history(self.app, item))
        self.add_target_action(menu, "沿用显示版本", target, self.app.switch_review_version)
        self.add_target_action(menu, "使用最新版本", target, self.app.use_latest_version)
        menu.add_command(label="全局使用最新版本", command=self.app.use_latest_globally,
                         state="normal" if self.app.doc.reviews else "disabled")
        menu.add_checkbutton(label="全局自动使用最新版本", variable=self.app.auto_latest,
                             command=self.app.update_auto_latest)
        menu.add_separator()
        self.add_target_action(menu, "应用当前批注", target, self.app.apply_current)
        self.add_target_action(menu, "应用当前批注及其子批注", target, self.app.apply_branch)
        menu.add_command(label="应用所有一级批注", command=lambda: self.app.apply_all(include_children=False))
        menu.add_command(label="应用所有一级批注及其子批注", command=self.app.apply_all)
        menu.add_separator()
        self.add_target_action(menu, "删除当前批注", target, self.app.delete_current_review)
        menu.add_command(label="删除所有批注", command=self.app.delete_all_reviews,
                         state="normal" if self.app.doc.reviews else "disabled")
        menu.add_separator()
        self.app.add_visibility_commands(menu)
        menu.add_separator()
        menu.add_command(label="剪切", command=self.cut)
        menu.add_command(label="复制", command=self.copy)
        menu.add_command(label="粘贴", command=self.paste)
        menu.tk_popup(event.x_root, event.y_root)
        return "break"

    @staticmethod
    def add_target_action(menu, title, target, action):
        menu.add_command(label=title, state="normal" if target else "disabled",
                         command=lambda: action(target) if target else None)


class Editor:
    def __init__(self, root):
        self.root = root
        self.reviewer = "本地用户"
        try:
            saved_reviewer = json.loads(AUTHOR_SETTINGS.read_text(encoding="utf-8"))
            if valid_string(saved_reviewer) and 0 < len(saved_reviewer.strip()) <= 40 and "\n" not in saved_reviewer:
                self.reviewer = saved_reviewer.strip()
        except (OSError, ValueError):
            pass
        try:
            auto_latest = json.loads(VERSION_SETTINGS.read_text(encoding="utf-8")) is True
        except (OSError, ValueError):
            auto_latest = False
        self.auto_latest = tk.BooleanVar(root, value=auto_latest)
        installed = {name for name in families(root) if not name.startswith("@")}
        self.installed_fonts = sorted(installed, key=str.casefold)
        self.default_fonts = (
            next((name for name in ("楷体", "KaiTi", "SimSun", "Microsoft YaHei UI") if name in installed),
                 "TkDefaultFont"),
            next((name for name in ("Segoe Print", "Bradley Hand ITC", "Georgia") if name in installed),
                 "TkDefaultFont"),
        )
        try:
            preferred = json.loads(FONT_SETTINGS.read_text(encoding="utf-8"))
        except (OSError, ValueError):
            preferred = {}
        if not isinstance(preferred, dict):
            preferred = {}
        self.selected_fonts = tuple(preferred.get(key) if preferred.get(key) in self.installed_fonts else default
                                    for key, default in zip(("chinese", "latin"), self.default_fonts))
        self.type_layout = {}
        for key, _, default, minimum, maximum in TYPE_LAYOUT:
            stored = preferred.get(key)
            self.type_layout[key] = stored if type(stored) is int and minimum <= stored <= maximum else default
        sizes = {11: self.type_layout["annotation_size"], 13: 13, 15: self.type_layout["body_size"]}
        self.writing_fonts = {role: tuple(Font(root=root, family=family, size=size) for family in self.selected_fonts)
                              for role, size in sizes.items()}
        self.doc = Document()
        self.path = None
        self.name = "未命名"
        self.active = None
        self.reanchor_target = None
        self.saved = self.doc.serialize()
        self.recovery = Recovery(RECOVERY_DIR)
        self.recovery_job = None
        self.recovered_from = None
        self.recovery_saved = None
        self.undo = []
        self.redo = []
        self.last_edit = (None, 0)
        self.expanded = set()
        self.hidden_roots = set()
        self.visible_legacy = set()
        self.gutter_job = None
        self.paragraph_text = None
        self.paragraph_starts = []
        self.file_caption = tk.StringVar()
        self.count_caption = tk.StringVar()
        self.caret_caption = tk.StringVar()
        self.status = tk.StringVar(value="选中正文后按 Ctrl+M 添加批注。")
        root.geometry("1100x790")
        root.minsize(690, 480)
        root.configure(bg=CANVAS)
        root.option_add("*Font", (FONT, 10))
        root.protocol("WM_DELETE_WINDOW", self.close)
        root.bind("<Destroy>", self.cancel_recovery_timer, add=True)

        bar = tk.Frame(root, bg="#6b4935", padx=28, pady=12)
        bar.pack(fill="x")
        tk.Label(bar, text=TITLE, font=(SERIF, 22, "bold"), bg="#6b4935", fg=PAPER).pack(side="left")
        tk.Label(bar, textvariable=self.file_caption, bg="#6b4935", fg="#ffebc9", anchor="e").pack(side="right")

        tools = tk.Frame(root, bg=CANVAS, padx=25, pady=10)
        tools.pack(fill="x")
        tools.columnconfigure(1, weight=1, minsize=12)
        self.toolbar_menus_frame = tk.Frame(tools, bg=CANVAS)
        self.toolbar_menus_frame.grid(row=0, column=0, sticky="nsw")
        actions = tk.Frame(tools, bg=CANVAS)
        actions.grid(row=0, column=2, sticky="nse")
        self.button(actions, "新增批注", self.add_review, primary=True).pack(side="left", fill="y", padx=3)
        self.caret_apply = self.button(actions, "应用当前批注", lambda: self.run_caret_action(self.apply_current))
        self.caret_apply.pack(side="left", fill="y", padx=3)
        self.caret_delete = self.button(actions, "删除当前批注", lambda: self.run_caret_action(self.delete_current_review))
        self.caret_delete.pack(side="left", fill="y", padx=3)
        self.button(actions, "批注树", self.open_tree).pack(side="left", fill="y", padx=3)

        footer = tk.Frame(root, bg=CANVAS, padx=28)
        footer.pack(side="bottom", fill="x", pady=(0, 8))
        tk.Label(footer, textvariable=self.count_caption, bg=CANVAS, fg=MUTED).pack(side="right")
        tk.Label(footer, textvariable=self.caret_caption, bg=CANVAS, fg=ACCENT).pack(side="right", padx=8)
        tk.Label(footer, textvariable=self.status, bg=CANVAS, fg=INK, anchor="w").pack(side="left")

        workspace = tk.Frame(root, bg="#dfcba6", padx=1, pady=2)
        workspace.pack(expand=True, fill="both", padx=28, pady=(0, 8))
        page = tk.Frame(workspace, bg=PAPER, highlightthickness=1, highlightbackground=LINE)
        page.pack(expand=True, fill="both")
        self.gutter = tk.Canvas(page, width=63, bg="#f1e3c5", highlightthickness=0, takefocus=False)
        self.gutter.pack(side="left", fill="y")
        self.body = Body(page, self)
        scrollbar = ttk.Scrollbar(page, orient="vertical", command=self.body.yview)
        def update_scroll(first, last):
            scrollbar.set(first, last)
            self.body.dismiss_moved_hover()
            self.schedule_gutter()
        self.body.configure(yscrollcommand=update_scroll)
        self.gutter.bind("<Configure>", lambda _event: self.schedule_gutter())
        self.gutter.bind("<Destroy>", self.cancel_gutter)
        self.gutter.bind("<MouseWheel>", lambda event: self.body.yview_scroll(-3 if event.delta > 0 else 3, "units"))
        scrollbar.pack(side="right", fill="y")
        self.body.pack(side="left", expand=True, fill="both")

        self.build_menu()
        self.body.show()
        self.refresh()
        self.body.focus_set()

    def schedule_gutter(self):
        if self.gutter_job is None:
            self.gutter_job = self.root.after_idle(self.draw_gutter)

    def cancel_gutter(self, _event):
        if self.gutter_job is not None:
            self.root.after_cancel(self.gutter_job)
            self.gutter_job = None

    def draw_gutter(self):
        self.gutter_job = None
        text = self.doc.text
        if text is not self.paragraph_text:
            self.paragraph_text = text
            self.paragraph_starts = []
            offset = 0
            for paragraph in text.split("\n"):
                if paragraph.strip():
                    self.paragraph_starts.append(offset)
                offset += len(paragraph) + 1
        self.gutter.delete("all")
        width, height = self.gutter.winfo_width(), self.gutter.winfo_height()
        self.gutter.create_line(width - 1, 0, width - 1, height, fill=LINE)
        top = self.body.source("@0,0")
        bottom = self.body.source(f"@0,{height}")
        first = bisect_left(self.paragraph_starts, top)
        for index in range(max(0, first - 1), len(self.paragraph_starts)):
            offset = self.paragraph_starts[index]
            if offset > bottom:
                break
            info = self.body.dlineinfo(self.body.display(offset))
            if info:
                _, y, _, line_height, _ = info
                self.gutter.create_text(width - 14, y + line_height // 2, text=str(index + 1),
                                        anchor="e", font=("Georgia", 10), fill="#846a48")

    def button(self, parent, title, command, primary=False, quiet=False):
        control = tk.Button(parent, text=title, command=command, relief="flat", borderwidth=0,
                            padx=11, pady=5, cursor="hand2", highlightthickness=1,
                            highlightbackground=ACCENT if primary else LINE, highlightcolor=ACCENT,
                            bg=ACCENT if primary else (CARD if quiet else PAPER),
                            fg=PAPER if primary else INK, activebackground="#ead0a5", activeforeground=INK,
                            disabledforeground=MUTED)
        self.bind_shortcuts(control)
        return control

    def toolbar_menu(self, title):
        button = self.button(self.toolbar_menus_frame, f"{title} ▾", None)
        button.configure(padx=6, takefocus=True)
        button.paper_dropdown = True
        menu = PaperMenu(button, persistent=True)

        def show_menu():
            menu.tk_popup(button.winfo_rootx(), button.winfo_rooty() + button.winfo_height())

        button.configure(command=show_menu)
        button.bind("<Down>", self.shortcut(show_menu))
        button.bind("<Return>", self.shortcut(show_menu))
        button.pack(side="left", fill="y", padx=(3, 0))
        self.toolbar_menus[title] = menu
        return menu

    def build_menu(self):
        self.toolbar_menus = {}
        files = self.toolbar_menu("文件")
        for label, command, shortcut in (
            ("新建", self.new, "Ctrl+N"), ("打开项目或文本…", self.open_dialog, "Ctrl+O"),
            ("保存项目", self.save, "Ctrl+S"), ("项目另存为…", lambda: self.save(True), "Ctrl+Shift+S"),
            ("恢复草稿…", self.open_recovery, ""), ("打开保存备份…", self.open_backup, ""),
            ("打开应用前快照…", self.open_preapply, ""),
            ("导出正文为 TXT / Markdown…", self.export, ""),
            ("导出正文为 Word (.docx)…", lambda: self.export(as_word=True), ""),
            ("导出 Word（含批注）…", lambda: self.export(as_word=True, with_comments=True), ""),
            ("打开示例", self.open_sample, ""),
        ):
            files.add_command(label=label, command=command, accelerator=shortcut)
        edit = self.toolbar_menu("编辑")
        edit.add_command(label="撤销", command=self.undo_edit, accelerator="Ctrl+Z")
        edit.add_command(label="重做", command=self.redo_edit, accelerator="Ctrl+Y")
        reviews = self.toolbar_menu("批注")
        self.reviews_menu = reviews
        for label, command, shortcut in (
            ("新增批注", self.add_review, "Ctrl+M"), ("编辑当前批注", self.edit_active, ""),
            ("查看当前批注版本…", self.open_current_history, ""),
            ("查找批注与版本…", lambda: open_history(self), ""),
            ("设置用户名…", self.choose_reviewer, ""),
            ("导出 Agent 审阅快照…", self.export_agent_snapshot, ""),
            ("导入 Agent 建议…", self.import_agent_suggestions, ""),
            ("MCP 待审建议…", self.open_mcp_inbox, ""),
            ("批注树与归档", self.open_tree, "Ctrl+L"),
            ("确认新选区", self.confirm_reanchor, "Enter"),
            ("下一条待改", self.next_pending, "F7"), ("上一条待改", lambda: self.next_pending(-1), "Shift+F7"),
        ):
            reviews.add_command(label=label, command=command, accelerator=shortcut)
        reviews.add_separator()
        reviews.add_command(label="应用当前批注", command=self.apply_current, accelerator="Ctrl+Enter")
        reviews.add_command(label="应用当前批注及其子批注", command=self.apply_branch)
        reviews.add_command(label="应用所有一级批注", command=lambda: self.apply_all(include_children=False))
        reviews.add_command(label="应用所有一级批注及其子批注", command=self.apply_all, accelerator="Ctrl+Shift+Enter")
        reviews.add_separator()
        reviews.add_command(label="删除当前批注", command=self.delete_current_review)
        reviews.add_command(label="删除所有批注", command=self.delete_all_reviews)
        view = self.toolbar_menu("视图")
        self.add_visibility_commands(view)
        view.add_separator()
        view.add_command(label="编辑区字体…", command=self.choose_fonts)

        for keys, command in (
            ("<Control-n>", self.new), ("<Control-o>", self.open_dialog), ("<Control-s>", self.save),
            ("<Control-Shift-S>", lambda: self.save(True)), ("<Control-m>", self.add_review),
            ("<Control-Return>", self.apply_current), ("<Control-Shift-Return>", self.apply_all),
            ("<Control-l>", self.open_tree),
            ("<F7>", self.next_pending), ("<Shift-F7>", lambda: self.next_pending(-1)),
            ("<Control-z>", self.undo_edit), ("<Control-y>", self.redo_edit),
        ):
            self.root.bind_class("ReviewShortcuts", keys, self.shortcut(command))
        self.root.bind_class("ReviewShortcuts", "<Return>", self.reanchor_key)
        self.root.bind_class("ReviewShortcuts", "<Escape>", self.cancel_reanchor_key)
        self.bind_shortcuts(self.root)
        self.bind_shortcuts(self.body)

    def add_visibility_commands(self, menu):
        menu.add_command(label="折叠所有批注", command=lambda: self.set_review_visibility("collapsed"))
        menu.add_command(label="显示一级批注", command=lambda: self.set_review_visibility("first"))
        menu.add_command(label="显示所有批注", command=lambda: self.set_review_visibility("all"))

    def set_review_visibility(self, mode):
        self.expanded.clear()
        self.hidden_roots.clear()
        self.visible_legacy.clear()
        for item, parent, _, doc, owners in self.review_rows():
            if mode == "collapsed" and not parent:
                self.hidden_roots.add(item.id)
            elif mode == "all":
                if owners:
                    self.expanded.add(item.id)
                if item.legacy_parent and doc.get(item.legacy_parent):
                    self.visible_legacy.add(item.id)
        self.redraw()
        self.body.focus_set()

    def choose_fonts(self):
        window = tk.Toplevel(self.root)
        window.title("编辑区字体")
        window.transient(self.root)
        window.resizable(False, False)
        pane = ttk.Frame(window, padding=18)
        pane.pack(fill="both", expand=True)
        choices = [tk.StringVar(window, value=name) for name in self.selected_fonts]
        layout_values = {key: tk.StringVar(window, value=self.type_layout[key]) for key, *_ in TYPE_LAYOUT}
        buttons = []
        for row, (name, value) in enumerate(zip(("中文字体", "英文字体"), choices)):
            ttk.Label(pane, text=name).grid(row=row, column=0, sticky="w", padx=(0, 12), pady=4)
            picker = ttk.Combobox(pane, textvariable=value, values=self.installed_fonts, state="readonly", width=40)
            picker.grid(row=row, column=1, sticky="ew", pady=4)
            buttons.append(picker)
        for row, (key, label, _, minimum, maximum) in enumerate(TYPE_LAYOUT, start=2):
            ttk.Label(pane, text=label).grid(row=row, column=0, sticky="w", padx=(0, 12), pady=4)
            ttk.Spinbox(pane, from_=minimum, to=maximum, textvariable=layout_values[key], width=8).grid(
                row=row, column=1, sticky="w", pady=4
            )
        preview_fonts = {key: tuple(Font(root=window, family=name, size=self.type_layout[key])
                                    for name in self.selected_fonts) for key in ("body_size", "annotation_size")}
        sample = "正文 · Handwritten notes\n批注 · Café / Ελληνικά\n修改 · Revised text\n第二行正文 · かな 한글  ∑ ≥  😀"
        preview_frame = ttk.Frame(pane, width=570, height=224)
        preview_frame.grid(row=5, column=0, columnspan=2, sticky="ew", pady=12)
        preview_frame.pack_propagate(False)
        preview = tk.Text(preview_frame, wrap="char", bg=PAPER, fg=INK,
                          font=preview_fonts["body_size"][0], padx=12, pady=10, relief="flat", exportselection=False,
                          **line_spacing_options(BODY_GAP + self.type_layout["line_spacing"]))
        scroll = ttk.Scrollbar(preview_frame, orient="vertical", command=preview.yview)
        scroll.pack(side="right", fill="y")
        preview.configure(yscrollcommand=scroll.set)
        preview.pack(side="left", fill="both", expand=True)
        for tag, color in (("note", MUTED), ("proposal", ACCENT)):
            preview.tag_configure(tag, foreground=color, font=preview_fonts["annotation_size"][0],
                                  lmargin1=16, lmargin2=16, spacing1=0, spacing2=0, spacing3=1)
        preview.tag_configure("latin_body", font=preview_fonts["body_size"][1])
        preview.tag_configure("latin_annotation", font=preview_fonts["annotation_size"][1])
        preview.insert("1.0", sample)
        preview.tag_add("note", "2.0", "2.end")
        preview.tag_add("proposal", "3.0", "3.end")
        for index, line in enumerate(sample.splitlines(), start=1):
            style_latin(preview, f"{index}.0", line, "latin_annotation" if index in (2, 3) else "latin_body")
        preview.configure(state="disabled")

        def space_preview(extra):
            for tag in preview.tag_names():
                if tag.startswith("body_spacing_"):
                    preview.tag_remove(tag, "1.0", "end")
            space_body_rows(preview, "1.0", "1.end", preview_fonts["body_size"], extra)
            space_body_rows(preview, "4.0", "end-1c", preview_fonts["body_size"], extra)

        preview.bind("<Configure>", lambda _event: space_preview(int(preview.cget("spacing2")) - BODY_GAP))

        def read_layout():
            result = {}
            for key, _, _, minimum, maximum in TYPE_LAYOUT:
                try:
                    value = int(layout_values[key].get())
                except ValueError:
                    continue
                if minimum <= value <= maximum:
                    result[key] = value
            return result

        def update_preview(*_args):
            layout = read_layout()
            for key, pair in preview_fonts.items():
                for writing_font, family in zip(pair, choices):
                    writing_font.configure(family=family.get())
                    if key in layout:
                        writing_font.configure(size=layout[key])
            if "line_spacing" in layout:
                preview.configure(**line_spacing_options(BODY_GAP + layout["line_spacing"]))
                space_preview(layout["line_spacing"])

        def reset_fonts():
            for value, default in zip(choices, self.default_fonts):
                value.set(default)
            for key, _, default, _, _ in TYPE_LAYOUT:
                layout_values[key].set(default)

        def save_fonts():
            selected = tuple(value.get() for value in choices)
            layout = read_layout()
            if len(layout) != len(TYPE_LAYOUT):
                messagebox.showwarning("检查字号和行距", "请填写各选项允许范围内的整数。", parent=window)
                return
            try:
                prefs = {**dict(zip(("chinese", "latin"), selected)), **layout}
                save_local_settings(FONT_SETTINGS, prefs)
            except OSError as exc:
                messagebox.showerror("字体设置保存失败", str(exc), parent=window)
                return
            self.selected_fonts = selected
            self.type_layout = layout
            sizes = {11: layout["annotation_size"], 13: 13, 15: layout["body_size"]}
            for role, font_pair in self.writing_fonts.items():
                for writing_font, family in zip(font_pair, selected):
                    writing_font.configure(family=family, size=sizes[role])
            self.body.configure(**line_spacing_options(BODY_GAP + layout["line_spacing"]))
            window.destroy()
            self.redraw()
            self.body.focus_set()

        for value in (*choices, *layout_values.values()):
            value.trace_add("write", update_preview)
        actions = ttk.Frame(pane)
        actions.grid(row=6, column=0, columnspan=2, sticky="ew")
        ttk.Button(actions, text="恢复默认", command=reset_fonts).pack(side="left")
        ttk.Button(actions, text="保存设置", command=save_fonts).pack(side="right")
        ttk.Button(actions, text="取消", command=window.destroy).pack(side="right", padx=8)
        window.bind("<Escape>", self.shortcut(window.destroy))
        window.grab_set()
        buttons[0].focus_set()

    @staticmethod
    def shortcut(command):
        def invoke(_event):
            command()
            return "break"
        return invoke

    @staticmethod
    def bind_shortcuts(widget):
        widget.bindtags(("ReviewShortcuts", *widget.bindtags()))

    def refresh(self):
        self.schedule_gutter()
        self.update_caret_actions()
        snapshot = self.doc.serialize()
        dirty = snapshot != self.saved
        self.schedule_recovery(snapshot if dirty else None)
        mode = "  · 自动使用最新版" if self.auto_latest.get() else ""
        self.file_caption.set(f"{self.name}{mode}{'   ● 未保存' if dirty else ''}")
        self.root.title(f"{'* ' if dirty else ''}{self.name} · {TITLE}")
        items = list(self.review_rows())
        if self.reanchor_target and not any(item.id == self.reanchor_target and item.needs_review for item, *_ in items):
            self.reanchor_target = None
        self.reviews_menu.entryconfigure("确认新选区", state="normal" if self.reanchor_target else "disabled")
        for label in ("应用所有一级批注", "应用所有一级批注及其子批注", "删除所有批注"):
            self.reviews_menu.entryconfigure(label, state="normal" if items else "disabled")
        pending = sum(item.applicable for item, *_ in items)
        review_count = sum(item.needs_review for item, *_ in items)
        caption = f"{len(items)} 条批注 · {pending} 条待改"
        if review_count:
            caption += f" · {review_count} 条待复核"
        self.count_caption.set(f"{caption} · {len(self.doc.archive)} 条归档")
        for label in ("下一条待改", "上一条待改"):
            self.reviews_menu.entryconfigure(label, state="normal" if pending or review_count else "disabled")

    def update_caret_actions(self):
        item_id = self.body.caret_review_id()
        row = self.locate(item_id) if item_id else None
        self.caret_caption.set(f"当前第 {version_number(row[0])} 版" if row else "")
        self.caret_apply.configure(state="normal" if row and (row[0].ready or row[0].needs_review) else "disabled")
        self.caret_delete.configure(state="normal" if row else "disabled")
        if hasattr(self, "reviews_menu"):
            for label in ("编辑当前批注", "查看当前批注版本…", "应用当前批注", "应用当前批注及其子批注", "删除当前批注"):
                self.reviews_menu.entryconfigure(label, state="normal" if row else "disabled")

    def run_caret_action(self, action):
        if item_id := self.body.caret_review_id():
            action(item_id)

    def remember(self, group=None):
        now = monotonic()
        last_group, last_time = self.last_edit
        if group is None or group != last_group or now - last_time > 0.85 or not self.undo:
            state = (deepcopy(self.doc), self.active, self.body.source("insert"))
            self.undo.append(state)
            if len(self.undo) > 100:
                self.undo.pop(0)
        self.redo.clear()
        self.last_edit = (group, now)

    def restore(self, source, target):
        if not source:
            return
        target.append((deepcopy(self.doc), self.active, self.body.source("insert")))
        previous, active_before = self.doc, self.active
        self.doc, self.active, caret = source.pop()
        self.last_edit = (None, 0)
        if self.auto_latest.get():
            self.select_latest_globally()
        if not self.restore_text_projection(previous, active_before, caret):
            self.redraw(caret, "caret")
        self.body.focus_set()

    def projection_range(self, start, end, text):
        left = text.rfind("\n", 0, start) + 1
        newline = text.find("\n", end)
        return left, len(text) if newline < 0 else newline

    @staticmethod
    def crosses_projection(doc, left, right):
        return any(item.start <= right and left < item.end and (item.start < left or item.end > right)
                   for item in doc.reviews)

    def restore_text_projection(self, previous, active_before, caret):
        old, new = previous.text, self.doc.text
        if old == new or self.active != active_before or self.body.layout_width != self.body.winfo_width():
            return False
        start = 0
        limit = min(len(old), len(new))
        while start < limit and old[start] == new[start]:
            start += 1
        tail = 0
        while tail < limit - start and old[-1 - tail] == new[-1 - tail]:
            tail += 1
        left, old_right = self.projection_range(start, len(old) - tail, old)
        _, right = self.projection_range(start, len(new) - tail, new)
        if self.crosses_projection(previous, left, old_right) or self.crosses_projection(self.doc, left, right):
            return False

        def outside(doc, end):
            for item in doc.reviews:
                if item.end <= left:
                    yield item
                elif item.start > end:
                    yield replace(item, start=item.start - end, end=item.end - end)

        if list(outside(previous, old_right)) != list(outside(self.doc, right)):
            return False
        self.body.replace_paragraph_projection(left, old_right, right, caret)
        current = {item.id: item for item, *_ in self.review_rows()}
        self.body.runs = [(current[item.id], start, end, mark, tag)
                          for item, start, end, mark, tag in self.body.runs]
        self.body.ellipses = {tag: (kind, current[item.id])
                               for tag, (kind, item) in self.body.ellipses.items()}
        self.refresh()
        return True

    def undo_edit(self):
        if self.undo:
            self.restore(self.undo, self.redo)
            self.status.set("已撤销。")

    def redo_edit(self):
        if self.redo:
            self.restore(self.redo, self.undo)
            self.status.set("已重做。")

    def redraw(self, caret=None, reveal=None):
        if self.auto_latest.get():
            self.select_latest_globally()
        if caret is None:
            caret = self.body.source("insert")
        top = self.body.source("@0,0")
        self.body.show(min(caret, len(self.doc.text)), min(top, len(self.doc.text)), reveal)
        self.refresh()

    def edit_body(self, spans, content, kind):
        content = normalize(content)
        if not valid_string(content):
            self.status.set("无法插入包含空字符或无效 Unicode 的文本。")
            return
        spans = sorted((start, end) for start, end in spans if self.doc.text[start:end] != content)
        if not spans:
            return
        start, end = spans[0]
        paragraph = None
        old_text = self.doc.text
        if len(spans) == 1 and self.body.layout_width == self.body.winfo_width():
            left, right = self.projection_range(start, end, old_text)
            if not self.crosses_projection(self.doc, left, right):
                paragraph = (left, right, right + len(content) - (end - start))
        group = ("body", "insert" if start == end else "delete") if kind == "body" else None
        self.remember(group)
        archived = 0
        inline_visible = bool(self.body.slots)
        for first, last in reversed(spans):
            archived += self.doc.replace(first, last, content)
            if paragraph is None and not inline_visible:
                self.body.raw("replace", self.body.display(first), self.body.display(last), content)
        if not self.locate(self.active):
            self.active = None
        if archived:
            self.status.set(f"正文已更新。{archived} 条失去完整选区的批注已移至归档。")
        if paragraph is not None:
            self.body.replace_paragraph_projection(*paragraph, start + len(content))
            self.refresh()
        elif inline_visible:
            self.redraw(start + len(content), "caret")
        else:
            self.body.tag_remove("sel", "1.0", "end")
            self.body.tag_remove("latin_body", "1.0", "end")
            style_latin(self.body, "1.0", self.doc.text, "latin_body")
            for tag in self.body.tag_names():
                if tag.startswith("body_spacing_"):
                    self.body.tag_remove(tag, "1.0", "end")
            self.body.space_rows()
            self.body.mark_set("insert", self.body.display(start + len(content)))
            self.body.paint_reviews()
            self.body.see("insert")
            self.refresh()

    def review_rows(self, doc=None, owners=(), depth=0):
        if doc is None:
            doc = self.doc
        for item, parent, level in doc.tree():
            yield item, parent or (owners[-1].id if owners else None), depth + level, doc, owners
            if item.draft:
                yield from self.review_rows(item.draft, (*owners, item), depth + level + 1)

    def locate(self, review_id):
        return next((row for row in self.review_rows() if row[0].id == review_id), None)

    def toggle_review(self, review_id, root=False):
        visible = review_id not in self.hidden_roots if root else review_id in self.expanded
        if visible:
            branch = {item.id for item, _, _, _, owners in self.review_rows()
                      if item.id == review_id or any(owner.id == review_id for owner in owners)}
            self.expanded.difference_update(branch)
            if root:
                self.hidden_roots.add(review_id)
        elif root:
            self.hidden_roots.discard(review_id)
        else:
            self.expanded.add(review_id)
        self.active = review_id
        self.redraw()
        self.body.focus_set()

    def choose_underlined_review(self, targets, event, root=False):
        if len(targets) == 1:
            self.toggle_review(targets[0], root=root)
            return
        menu = PaperMenu(self.body)
        for review, _, _, doc, _ in self.review_rows():
            if review.id in targets:
                visible = review.id not in self.hidden_roots if root else review.id in self.expanded
                state = "待复核 · " if review.needs_review else ""
                excerpt = self.tree_excerpt(doc.text[review.start:review.end])
                menu.add_command(label=f"{'隐藏' if visible else '显示'} · {state}{excerpt}",
                                 command=lambda item=review.id: self.toggle_review(item, root=root))
        menu.tk_popup(event.x_root, event.y_root)

    def add_review(self):
        proposal = self.body.proposal_selection()
        if proposal:
            parent, start, end = proposal
            doc = parent.draft or Document(parent.proposal)
        else:
            parent = None
            doc = self.doc
            start, end = self.body.selection()
        if start == end:
            self.status.set("请先选中正文或一段红色修改稿。")
            return
        existing = next((item for item in reversed(doc.reviews)
                         if (item.start, item.end) == (start, end)), None)
        if existing:
            self.activate(existing.id)
            self.status.set("相同选区已有批注。请双击行间文字编辑。")
        else:
            self.edit_review(doc, None, start, end, parent)

    def edit_active(self):
        if target := self.body.caret_review_id():
            self.activate(target, focus_note=True)
        else:
            self.status.set("请将光标放在灰色批注或未划线的红色修改文字中。")

    def open_current_history(self):
        if target := self.body.caret_review_id():
            open_history(self, target)

    def choose_reviewer(self):
        value = simpledialog.askstring("设置用户名", "输入用于署名的用户名（最多 40 个字符）。",
                                       initialvalue=self.reviewer, parent=self.root)
        if value is None:
            return
        value = value.strip()
        if not value or len(value) > 40 or "\n" in value or "\r" in value or not valid_string(value):
            messagebox.showwarning("检查用户名", "请输入 1 到 40 个字符的单行用户名。", parent=self.root)
            return
        try:
            save_local_settings(AUTHOR_SETTINGS, value)
        except OSError as exc:
            messagebox.showerror("用户名保存失败", str(exc), parent=self.root)
            return
        self.reviewer = value
        self.status.set(f"此后的批注版本将署名为「{value}」。")

    def begin_reanchor(self, review_id):
        row = self.locate(review_id)
        if row and row[0].needs_review:
            self.reanchor_target = review_id
            self.activate(review_id)
            layer = "父级修改稿" if row[4] else "正文"
            self.status.set(f"在{layer}中拖选新范围，按 Enter 确认，Esc 取消。")

    def reanchor_key(self, _event):
        if self.reanchor_target:
            self.confirm_reanchor()
            return "break"

    def cancel_reanchor_key(self, _event):
        if self.reanchor_target:
            self.reanchor_target = None
            self.refresh()
            self.status.set("已取消重新选区。")
            return "break"

    def confirm_reanchor(self):
        row = self.locate(self.reanchor_target)
        if not row:
            return
        review, _, _, doc, owners = row
        proposal = self.body.proposal_selection()
        if owners:
            if not proposal or proposal[0] is not owners[-1]:
                self.status.set("请在这条批注原来的父级修改稿中选择新范围。")
                return
            _, start, end = proposal
        else:
            if proposal:
                self.status.set("请在正文中选择新范围。")
                return
            start, end = self.body.selection()
        try:
            doc.check_reanchor(review, start, end)
        except ValueError as exc:
            self.status.set(str(exc))
            return
        if (review.start, review.end) != (start, end):
            self.remember()
            doc.reanchor(review, start, end)
        self.reanchor_target = None
        self.activate(review.id, focus_note=True)
        self.status.set("已调整选区。核对修改稿后可恢复待应用。")

    def review_comparison(self, parent, original, current):
        frame = tk.Frame(parent, bg=PAPER)
        frame.pack(fill="x", pady=(0, 8))
        for column, (caption, value) in enumerate((("调整前选区", original), ("当前选区", current))):
            frame.columnconfigure(column, weight=1, uniform="review")
            panel = tk.Frame(frame, bg=PAPER)
            panel.grid(row=0, column=column, sticky="ew", padx=(0, 8) if not column else 0)
            tk.Label(panel, text=caption, bg=PAPER, fg=ACCENT, anchor="w").pack(fill="x")
            box = tk.Text(panel, height=3, width=22, wrap="char", bg=CARD, fg=INK,
                          font=self.writing_fonts[11][0], padx=5, pady=5, relief="flat")
            scroll = ttk.Scrollbar(panel, orient="vertical", command=box.yview)
            scroll.pack(side="right", fill="y")
            box.configure(yscrollcommand=scroll.set)
            box.pack(fill="both", expand=True)
            box.insert("1.0", value)
            box.configure(state="disabled")

    def edit_review(self, doc, review, start, end, parent=None, base_number=None):
        window = tk.Toplevel(self.root, bg=CANVAS)
        window.withdraw()
        pending = bool(review and review.needs_review)
        heading = "编辑批注" if review else "新增批注"
        window.title(heading)
        window.transient(self.root)
        window.columnconfigure(0, weight=1)
        window.rowconfigure(1, weight=1)
        masthead = tk.Frame(window, bg="#6b4935", padx=24, pady=13)
        masthead.grid(row=0, column=0, sticky="ew")
        tk.Label(masthead, text=heading, bg="#6b4935", fg=PAPER,
                 font=(SERIF, 18, "bold"), anchor="w").pack(fill="x")
        sheet = tk.Frame(window, bg=PAPER, padx=19, pady=12,
                         highlightbackground=LINE, highlightthickness=1)
        sheet.grid(row=1, column=0, sticky="nsew", padx=20, pady=(15, 10))
        ribbon = tk.Frame(sheet, bg=CARD, padx=11, pady=7, highlightbackground=LINE, highlightthickness=1)
        ribbon.pack(fill="x", pady=(0, 12))
        tk.Label(ribbon, text=self.tree_excerpt(doc.text[start:end]), bg=CARD, fg=INK,
                 font=(SERIF, 13), anchor="w").pack(fill="x")
        revisions = versions_of(review) if review else ()
        active_number = version_number(review) if review else 0
        selected_number = base_number or active_number
        source = revisions[selected_number - 1] if revisions else None
        editing_base = base_number is not None
        if review:
            version_row = tk.Frame(ribbon, bg=CARD)
            version_row.pack(fill="x", pady=(4, 0))
            author = " ".join(review.author.split()) or "未署名"
            short_author = author[:12] + ("…" if len(author) > 12 else "")
            tk.Label(version_row, text=f"当前第 {active_number} 版 · {short_author}", bg=CARD, fg=MUTED,
                     anchor="w").pack(side="left", padx=(0, 8))
            labels = [f"第 {number} 版 · {revision.author or '未署名'} · {timestamp_label(revision.timestamp)}"
                      for number, revision in enumerate(revisions, start=1)]
            picker = tk.Button(version_row, text=f"{labels[selected_number - 1]}  ▾", bg=PAPER, fg=INK,
                               activebackground="#ead0a5", activeforeground=INK, disabledforeground=MUTED,
                               relief="flat", padx=8, pady=4, anchor="w", width=27,
                               state="normal" if len(labels) > 1 else "disabled")
            picker.pack(side="left", fill="x", expand=True)
            version_menu = PaperMenu(picker, persistent=True, scrollable=True)
            for number, label in enumerate(labels, start=1):
                version_menu.add_command(label=label, command=lambda choice=number: select_in_dialog(choice))

            def open_versions():
                if len(labels) > 1:
                    version_menu.tk_popup(picker.winfo_rootx(), picker.winfo_rooty() + picker.winfo_height(),
                                          selected_number - 1)

            picker.configure(command=open_versions)
            picker.bind("<Down>", self.shortcut(open_versions))
            picker.bind("<Return>", self.shortcut(open_versions))
            version_actions = tk.Frame(ribbon, bg=CARD)
            version_actions.pack(fill="x", pady=(5, 0))
            version_style = dict(bg=PAPER, fg=INK, activebackground="#ead0a5", activeforeground=INK,
                                 disabledforeground=MUTED, relief="flat", padx=9, pady=3)
            use_current = tk.Button(version_actions, text="使用所选版本",
                                    command=lambda: use_in_dialog(selected_number),
                                    state="disabled" if self.auto_latest.get() and selected_number != len(revisions)
                                    else "normal", **version_style)
            use_current.pack(side="left", padx=(0, 6))
            tk.Button(version_actions, text="使用最新版本", command=lambda: use_in_dialog(len(revisions)),
                      **version_style).pack(side="left")
        tk.Label(sheet, text=f"保存时署名为「{self.reviewer}」", bg=PAPER, fg=MUTED,
                 anchor="w").pack(fill="x", pady=(0, 4))

        def hint():
            if editing_base:
                return "基于所选版本保存时，会新增一版。"
            if self.auto_latest.get() and selected_number != len(revisions):
                return "正在自动使用最新版。可以查阅旧版，或编辑后保存为新版本。"
            if selected_number != active_number:
                return "直接保存会切换到所选版本。修改后保存会新增一版。"
            if review.author == self.reviewer:
                return "「保存批注」更新你的当前版本，另存为新版本可保留这一版。"
            return "编辑他人的批注时，保存会新增一版并保留原记录。"

        if review:
            save_hint = tk.Label(sheet, text=hint(), bg=PAPER, fg=MUTED, anchor="w")
            save_hint.pack(fill="x", pady=(0, 4))
        confirm = tk.BooleanVar(window, value=False)
        if pending:
            self.review_comparison(sheet, review.review_context if review.review_context is not None else "此旧版批注未记录调整前选区。",
                                   doc.text[start:end])
            tk.Checkbutton(sheet, text="已核对当前选区和修改稿，恢复待应用", variable=confirm,
                           bg=PAPER, activebackground=PAPER, fg=ACCENT, anchor="w").pack(fill="x", pady=(0, 7))
        boxes = []
        for caption, value, color in (("批注", source.note if source else "", MUTED),
                                      ("修改", source.proposal if source else "", ACCENT)):
            tk.Label(sheet, text=caption, bg=PAPER, fg=color, anchor="w",
                     font=(SERIF, 12, "bold")).pack(fill="x")
            box = tk.Text(sheet, height=3, wrap="char", bg="#fffaec", fg=color, font=self.writing_fonts[13][0],
                          highlightthickness=1, highlightbackground=LINE, highlightcolor=ACCENT,
                          relief="flat", padx=10, pady=6, undo=True, insertbackground=ACCENT)
            box.pack(fill="both", expand=True, pady=(3, 8))
            box.tag_configure("latin", font=self.writing_fonts[13][1])
            box.insert("1.0", value)
            style_latin(box, "1.0", value, "latin")
            box.edit_modified(False)
            box.bind("<<Modified>>", self.style_input)
            boxes.append(box)
        delete = tk.BooleanVar(window, value=source.delete_empty if source else False)
        actions = tk.Frame(window, bg=CANVAS)
        actions.grid(row=2, column=0, sticky="ew", padx=20, pady=(2, 15))
        actions.columnconfigure(0, weight=1)
        tk.Checkbutton(actions, text="修改留空时删除原文", variable=delete, bg=CANVAS,
                       activebackground=CANVAS, fg=INK).grid(row=0, column=0, sticky="w")

        def input_values():
            note, proposal = (normalize(box.get("1.0", "end-1c")) for box in boxes)
            return note, proposal, delete.get()

        def discard_dialog_changes():
            if input_values() == (source.note, source.proposal, source.delete_empty) and not confirm.get():
                return True
            return messagebox.askokcancel("切换版本", "切换会放弃弹窗中尚未保存的改动。", parent=window)

        def select_in_dialog(number):
            nonlocal selected_number, source, editing_base
            if number == selected_number or not discard_dialog_changes():
                return
            selected_number = number
            source = revisions[number - 1]
            editing_base = False
            picker.configure(text=f"{labels[number - 1]}  ▾")
            use_current.configure(state="disabled" if self.auto_latest.get() and number != len(revisions) else "normal")
            for box, value in zip(boxes, (source.note, source.proposal)):
                box.delete("1.0", "end")
                box.insert("1.0", value)
                box.edit_reset()
                box.edit_modified(False)
                style_latin(box, "1.0", value, "latin")
                box.see("1.0")
            delete.set(source.delete_empty)
            confirm.set(False)
            save_hint.configure(text=hint())

        def use_in_dialog(number):
            if discard_dialog_changes():
                window.destroy()
                self.switch_review_version(review.id, number)
                self.body.focus_set()

        def save_review(*, pick_range=False, new_version=False):
            note, proposal, delete_empty = input_values()
            if not valid_string(note) or not valid_string(proposal):
                messagebox.showerror("无法保存", "输入含有无效字符。", parent=window)
                return
            historical = selected_number != active_number
            edited = source and (note, proposal, delete_empty) != (source.note, source.proposal, source.delete_empty)
            switch_only = historical and not editing_base and not edited and not new_version
            if switch_only and self.auto_latest.get():
                messagebox.showwarning("正在自动使用最新版", "请取消全局自动使用最新版本后再切换到旧版。", parent=window)
                return
            if not switch_only and not (note or proposal or delete_empty):
                if pick_range or new_version:
                    messagebox.showwarning("检查批注内容", "请先保留批注、修改稿或明确的删除建议。", parent=window)
                    return
                if historical:
                    messagebox.showwarning("检查批注内容", "请填写要保存的新版本内容。", parent=window)
                    return
                if review is not None:
                    self.remember()
                    doc.dismiss(review.id)
                    self.active = None
                window.destroy()
                self.redraw()
                return
            if review and not historical and not edited and not new_version and (not confirm.get() or pick_range):
                window.destroy()
                if pick_range:
                    self.begin_reanchor(review.id)
                else:
                    self.body.focus_set()
                return
            self.remember()
            item = review or doc.add(start, end)
            if parent is not None:
                parent.draft = doc
                self.expanded.add(parent.id)
            if switch_only:
                item.select_version(selected_number)
            else:
                changed = item.revise(self.reviewer, note, proposal, delete_empty,
                                      overwrite_own=not editing_base and not historical,
                                      checkpoint=new_version or (historical and edited),
                                      base=source if historical else None)
            if confirm.get() and not pick_range:
                item.confirm_context()
            window.destroy()
            if pick_range:
                self.begin_reanchor(item.id)
                return
            self.activate(item.id, reveal=review is not None)
            if switch_only:
                self.status.set(f"已切换到第 {selected_number} 版，署名「{item.author or '未署名'}」。")
            elif changed:
                self.status.set(f"已保存第 {version_number(item)} 版，署名「{self.reviewer}」。")

        tk.Button(actions, text="保存批注", command=save_review, bg=ACCENT, fg=PAPER,
                  relief="flat", padx=15, pady=5, cursor="hand2").grid(row=1, column=3, pady=(6, 0))
        secondary = dict(bg=PAPER, fg=INK, activebackground="#ead0a5", activeforeground=INK,
                         relief="flat", padx=13, pady=5, cursor="hand2", disabledforeground=MUTED)
        tk.Button(actions, text="保存批注为新版本", command=lambda: save_review(new_version=True),
                  state="normal" if review else "disabled", **secondary).grid(row=1, column=2, padx=8, pady=(6, 0))
        tk.Button(actions, text="取消", command=window.destroy, **secondary).grid(row=1, column=1, pady=(6, 0))
        if pending:
            tk.Button(actions, text="保存并重新选区…", command=lambda: save_review(pick_range=True), **secondary).grid(
                row=0, column=1, columnspan=3, sticky="e"
            )
        boxes[0].bind("<Tab>", self.shortcut(boxes[1].focus_set))
        boxes[1].bind("<Shift-Tab>", self.shortcut(boxes[0].focus_set))
        window.bind("<Escape>", self.shortcut(window.destroy))
        window.bind("<Control-Return>", self.shortcut(save_review))
        window.update_idletasks()
        available_width = max(1, window.winfo_screenwidth() - 48)
        available_height = max(1, window.winfo_screenheight() - 90)
        width = min(760 if pending else 720, available_width)
        height = min(max(715 if pending else 610, window.winfo_reqheight()), available_height)
        window.minsize(min(520, width), min(565 if pending else 490, height))
        window.geometry(f"{width}x{height}")
        window.deiconify()
        window.grab_set()
        boxes[0].focus_set()

    @staticmethod
    def style_input(event):
        box = event.widget
        if box.edit_modified():
            box.edit_modified(False)
            box.tag_remove("latin", "1.0", "end")
            style_latin(box, "1.0", box.get("1.0", "end-1c"), "latin")

    def activate(self, review_id, focus_note=False, reveal=True):
        row = self.locate(review_id)
        if not row:
            return
        item, _, _, doc, owners = row
        if item.legacy_parent and doc.get(item.legacy_parent):
            self.visible_legacy.add(item.id)
        self.hidden_roots.discard(owners[0].id if owners else item.id)
        self.expanded.update(owner.id for owner in owners)
        if owners and reveal:
            self.expanded.add(item.id)
        self.active = review_id
        self.redraw(owners[0].start if owners else item.start, "card")
        self.body.focus_set()
        if focus_note:
            self.edit_review(doc, item, item.start, item.end)
        self.last_edit = (None, 0)

    def next_pending(self, direction=1):
        rows = [review for review, *_ in self.review_rows()]
        pending = [review for review in rows if review.ready or review.needs_review]
        if not pending:
            self.status.set("没有待应用的建议。")
            return
        active_row = next((index for index, review in enumerate(rows) if review.id == self.active), None)
        if active_row is None:
            position = self.body.source("insert")
            ordered = rows if direction > 0 else rows[::-1]
            current = next((review for review in ordered if (review.ready or review.needs_review) and
                            (review.start - position) * direction >= 0), None)
            target = current or (pending[0] if direction > 0 else pending[-1])
        else:
            target = next(rows[(active_row + step * direction) % len(rows)] for step in range(1, len(rows) + 1)
                          if rows[(active_row + step * direction) % len(rows)] in pending)
        self.activate(target.id)
        state = "待复核" if target.needs_review else "待应用"
        self.status.set(f"{state} {pending.index(target) + 1} / {len(pending)}   ·   F7 下一条")

    def delete_current_review(self, review_id=None):
        review_id = review_id or self.body.caret_review_id()
        row = self.locate(review_id)
        if not row:
            return
        self.remember()
        before = sum(1 for _ in self.review_rows())
        row[3].delete_review_tree(review_id)
        remaining = {review.id for review, *_ in self.review_rows()}
        self.expanded.intersection_update(remaining)
        self.hidden_roots.intersection_update(remaining)
        self.visible_legacy.intersection_update(remaining)
        if self.active not in remaining:
            self.active = None
        self.redraw()
        self.status.set(f"已删除 {before - len(remaining)} 条批注，可按 Ctrl+Z 撤销。")

    def delete_all_reviews(self):
        count = sum(1 for _ in self.review_rows())
        if not count or not messagebox.askokcancel(
            "删除所有批注", f"删除当前文稿中的 {count} 条批注（含子批注）？可以撤销。", parent=self.root
        ):
            return
        self.remember()
        self.doc.reviews.clear()
        self.active = None
        self.expanded.clear()
        self.hidden_roots.clear()
        self.visible_legacy.clear()
        self.redraw()
        self.status.set(f"已删除 {count} 条批注，可按 Ctrl+Z 撤销。")

    def switch_review_version(self, review_id, number=None):
        row = self.locate(review_id)
        if not row:
            return
        item = row[0]
        latest = len(item.versions) + 1
        number = version_number(item) if number is None else number
        if not 1 <= number <= latest:
            return
        if self.auto_latest.get() and number != latest:
            self.status.set("已开启全局自动使用最新版本。取消勾选后可切换到旧版。")
            return
        if number != version_number(item):
            self.remember()
            item.select_version(number)
            self.redraw()
        self.body.focus_set()
        self.status.set(f"正在使用第 {number} 版，署名「{item.author or '未署名'}」。")

    def use_latest_version(self, review_id):
        row = self.locate(review_id)
        if row:
            self.switch_review_version(review_id, len(row[0].versions) + 1)

    def select_latest_globally(self):
        return sum(item.select_version(len(item.versions) + 1) for item, *_ in self.review_rows())

    def use_latest_globally(self):
        if any(item.active_version is not None for item, *_ in self.review_rows()):
            self.remember()
            changed = self.select_latest_globally()
            self.redraw()
            self.status.set(f"已将 {changed} 条批注切换到最新版本。")
        else:
            self.status.set("文稿中的批注已使用最新版本。")

    def update_auto_latest(self):
        enabled = self.auto_latest.get()
        try:
            save_local_settings(VERSION_SETTINGS, enabled)
        except OSError as exc:
            self.auto_latest.set(not enabled)
            messagebox.showerror("无法保存版本设置", str(exc), parent=self.root)
            return
        if enabled:
            self.use_latest_globally()
        self.refresh()
        self.status.set("已开启全局自动使用最新版本。" if enabled else "已关闭全局自动使用最新版本。")

    def before_child_application(self, owner, children):
        if owner is None:
            return None
        previous = deepcopy(current_revision(owner))
        for child in children:
            retained = previous.draft.get(child.id)
            retained.versions.clear()
            retained.active_version = None
        return previous

    def apply_current(self, review_id=None):
        row = self.locate(review_id or self.body.caret_review_id())
        if row and row[0].needs_review:
            self.status.set("这条批注待复核。请在编辑窗口核对当前选区和修改稿后确认。")
            self.activate(row[0].id, focus_note=True)
            return
        if not row:
            self.status.set("请将光标放在行间批注或未划线的修改文字中。")
            return
        if not row[0].ready:
            self.status.set("这条批注还没有可应用的修改稿。")
            return
        item, _, _, doc, owners = row
        covered = len(doc.covered_by(item))
        alternatives = len(item.versions)
        notices = []
        if alternatives:
            notices.append(f"应用第 {version_number(item)} 版后，将清理另外 {alternatives} 个版本及其子批注。")
        if covered:
            notices.append(f"还有 {covered} 条批注将随当前修改归档。")
        if notices and not messagebox.askokcancel(
                "确认应用", f"将使用第 {version_number(item)} 版。\n" + "\n".join(notices), parent=self.root):
            return
        if alternatives and not self.keep_preapply():
            return
        self.remember()
        flagged_before = {review.id for review in doc.reviews if review.needs_review}
        owner = owners[-1] if owners else None
        previous = self.before_child_application(owner, [item])
        _, promoted = doc.apply([item])
        if owner:
            owner.revise(self.reviewer, owner.note, doc.text, owner.delete_empty, previous=previous)
        self.active = None
        self.redraw(owners[0].start if owners else item.start, "caret")
        newly_flagged = sum(review.needs_review and review.id not in flagged_before for review in doc.reviews)
        status = "已更新父级修改稿。" if owners else "已更新正文。"
        if newly_flagged:
            status += f" {newly_flagged} 条受影响批注待复核。"
        if promoted:
            status += f" {promoted} 条子批注已迁到新文字。"
        if alternatives:
            status += f" 已清理 {alternatives} 个其他版本及其子批注。"
        self.status.set(status)

    def apply_branch(self, review_id=None):
        review_id = review_id or self.body.caret_review_id()
        row = self.locate(review_id)
        if not row or row[0].needs_review:
            self.apply_current(review_id)
            return
        item, _, _, doc, owners = row
        legacy = [child for child, _ in doc.legacy_children(item)]
        if not legacy and (not item.draft or not item.draft.reviews):
            self.apply_current(review_id)
            return
        self.apply_group(doc, [item, *legacy], include_children=True, owner=owners[-1] if owners else None)

    def apply_all(self, include_children=True):
        candidates = self.doc.reviews if include_children else [
            item for item, parent, _ in self.doc.tree() if parent is None
        ]
        self.apply_group(self.doc, candidates, include_children)

    def apply_group(self, root_doc, candidates, include_children, owner=None):
        plans = []
        conflicts = []
        waiting = set()

        def visit(doc, items, draft_owner=None):
            blocked_owners = set()
            local_waiting = {item.id for item in items if item.needs_review}
            waiting.update(local_waiting)
            for item in items:
                if include_children and item.draft and visit(item.draft, item.draft.reviews, item):
                    blocked_owners.add(item.id)
            ready, blocked = doc.batch(items)
            conflicts.extend(item.id for item in blocked)
            ready = [item for item in ready if item.id not in blocked_owners]
            if ready:
                plans.append((doc, draft_owner, ready))
            return bool(blocked or blocked_owners or local_waiting)

        visit(root_doc, candidates, owner)
        count = sum(len(items) for _, _, items in plans)
        if not count:
            if conflicts:
                self.open_tree(conflicts[0], set(conflicts))
                self.status.set(f"有 {len(conflicts)} 条建议范围重叠，请先逐条处理。")
            elif waiting:
                self.status.set(f"已跳过 {len(waiting)} 条待复核批注。")
            else:
                self.status.set("没有待应用的建议。")
            return
        summary = f"将处理 {count} 条可应用的修改建议。"
        if include_children:
            summary += "\n先应用子批注，再应用父级修改。"
        else:
            summary += "\n未应用的子批注会迁到新文字。"
        if conflicts:
            summary += f"\n{len(conflicts)} 条重叠建议及其所属修改稿将保留。"
        if waiting:
            summary += f"\n跳过 {len(waiting)} 条待复核批注及其父级修改。"
        covered = {item.id for doc, _, ready in plans for review in ready for item in doc.covered_by(review)}
        if covered:
            summary += f"\n另有 {len(covered)} 条范围被完全覆盖的同层批注将归档。"
        summary += "\n有多个版本的批注在应用后只保留所用版本，其他版本及其子批注会清理。"
        if not messagebox.askokcancel("确认应用批注", summary, parent=self.root):
            return
        if any(item.versions for _, _, items in plans for item in items) and not self.keep_preapply():
            return
        self.remember()
        applied = 0
        promoted = 0
        applied_objects = set()
        draft_changes = []
        for doc, draft_owner, ready in plans:
            eligible = [item for item in ready if not include_children or item.draft is None or not any(
                child.needs_review for child, *_ in self.review_rows(item.draft)
            )]
            if not eligible:
                continue
            previous = self.before_child_application(draft_owner, eligible)
            count_applied, count_promoted = doc.apply(eligible)
            applied_objects.update(id(item) for item in eligible if doc.get(item.id) is None)
            applied += count_applied
            promoted += count_promoted
            if draft_owner and draft_owner.proposal != doc.text:
                draft_owner.proposal = doc.text
                draft_changes.append((draft_owner, previous))
        for draft_owner, previous in draft_changes:
            if id(draft_owner) not in applied_objects:
                draft_owner.revise(self.reviewer, draft_owner.note, draft_owner.proposal, draft_owner.delete_empty,
                                   previous=previous)
        if not self.locate(self.active):
            self.active = None
        self.redraw(reveal="caret")
        skipped = sum(item.needs_review for item, *_ in self.review_rows())
        status = f"已应用 {applied} 条建议。"
        if promoted:
            status += f" {promoted} 条未应用的子批注已迁到新文字。"
        if skipped:
            status += f" {skipped} 条批注待复核。"
        self.status.set(status)
        if conflicts:
            self.open_tree(conflicts[0], set(conflicts))

    def open_tree(self, selected=None, conflicts=frozenset()):
        window = tk.Toplevel(self.root)
        window.title("批注树与归档")
        window.geometry("720x480")
        window.minsize(480, 300)
        window.transient(self.root)
        layout = ttk.Frame(window, padding=12)
        layout.pack(fill="both", expand=True)
        layout.columnconfigure(0, weight=1)
        layout.rowconfigure(0, weight=3)
        layout.rowconfigure(1, weight=2)
        tree = ttk.Treeview(layout, columns=("state",), selectmode="browse")
        tree.heading("#0", text="正文选区")
        tree.heading("state", text="状态")
        tree.column("state", width=130, stretch=False)
        tree.grid(row=0, column=0, sticky="nsew")
        scroll = ttk.Scrollbar(layout, orient="vertical", command=tree.yview)
        scroll.grid(row=0, column=1, sticky="ns")
        tree.configure(yscrollcommand=scroll.set)
        previews = {}
        for item, parent, _, doc, _owners in self.review_rows():
            excerpt = doc.text[item.start:item.end]
            state = "仅批注"
            if item.needs_review:
                state = "待复核"
            elif item.id in conflicts:
                state = "替换范围重叠"
            elif item.proposal:
                state = "待替换"
            elif item.delete_empty:
                state = "待删除"
            tree.insert(parent or "", "end", iid=item.id, text=self.tree_excerpt(excerpt), values=(state,), open=True)
            previews[item.id] = (excerpt, item, True)
        history = list(self.history_rows(self.doc))
        if history:
            tree.insert("", "end", iid="archive", text="归档", values=(f"{len(history)} 条",), open=False)
        history_ids = {item.id for item, _ in history}
        for item, _ in history:
            label = "Word 批注缺少正文选区" if item.word_unanchored else REASONS[item.reason]
            excerpt = item.note if item.word_unanchored else item.excerpt
            tree.insert("archive", "end", iid=item.id, text=self.tree_excerpt(excerpt), values=(label,))
            previews[item.id] = (item.excerpt, item, False)
        for item, owner in history:
            parent = item.parent_id if item.parent_id in history_ids else owner
            if parent in history_ids and parent != item.id:
                try:
                    tree.move(item.id, parent, "end")
                except tk.TclError:
                    pass

        detail = tk.Text(layout, height=7, wrap="char", padx=8, pady=7, state="disabled")
        detail.grid(row=1, column=0, columnspan=2, sticky="nsew", pady=9)

        def preview(_event=None):
            selection = tree.selection()
            row = previews.get(selection[0]) if selection else None
            detail.configure(state="normal")
            detail.delete("1.0", "end")
            if row:
                excerpt, item, _ = row
                suggestion = item.proposal or ("（删除原文）" if item.delete_empty else "（未填写）")
                detail.insert("1.0", f"{item.author or '未署名'} · {timestamp_label(item.timestamp)} · 第 {version_number(item)} 版\n\n"
                                     f"原文\n{excerpt}\n\n批注\n{item.note}\n\n替换正文为\n{suggestion}")
            detail.configure(state="disabled")

        def navigate(_event=None):
            selection = tree.selection()
            row = previews.get(selection[0]) if selection else None
            if row and row[2]:
                window.destroy()
                self.activate(row[1].id)

        tree.bind("<<TreeviewSelect>>", preview)
        tree.bind("<Double-1>", navigate)
        tree.bind("<Return>", navigate)
        window.bind("<Escape>", lambda _event: window.destroy())
        ttk.Button(layout, text="在正文中定位", command=navigate).grid(row=2, column=0, sticky="e")
        if selected in previews:
            tree.selection_set(selected)
            tree.see(selected)
        tree.focus_set()
        window.grab_set()

    def history_rows(self, doc, owner=None):
        for item in doc.archive:
            yield item, owner
            if item.draft:
                yield from self.history_rows(item.draft, item.id)
        for item in doc.reviews:
            if item.draft:
                yield from self.history_rows(item.draft)

    @staticmethod
    def tree_excerpt(excerpt):
        condensed = " ".join(excerpt.split()) or "（空白选区）"
        return condensed[:55] + ("…" if len(condensed) > 55 else "")

    def safe_to_leave(self):
        if self.doc.serialize() == self.saved:
            return True
        choice = messagebox.askyesnocancel("保存项目", "当前项目有未保存的修改。是否保存？", parent=self.root)
        return choice is False or (choice is True and self.save())

    def schedule_recovery(self, snapshot):
        if snapshot is None:
            if self.recovery_saved is not None or self.recovery_job is not None:
                self.clear_recovery()
        elif self.recovery_job is None and snapshot != self.recovery_saved:
            self.recovery_job = self.root.after(3000, self.flush_recovery)

    def flush_recovery(self):
        self.recovery_job = None
        snapshot = self.doc.serialize()
        if snapshot == self.saved or snapshot == self.recovery_saved:
            return
        try:
            self.recovery.write(self.name, snapshot)
            self.recovery_saved = snapshot
            if self.recovered_from:
                self.recovery.retire(*self.recovered_from)
                self.recovered_from = None
        except OSError as exc:
            self.status.set(f"自动恢复草稿写入失败，请手动保存。{exc}")

    def cancel_recovery_timer(self, event=None):
        if event is not None and event.widget is not self.root:
            return
        if self.recovery_job is not None:
            self.root.after_cancel(self.recovery_job)
            self.recovery_job = None

    def clear_recovery(self):
        self.cancel_recovery_timer()
        try:
            self.recovery.clear()
            if self.recovered_from:
                self.recovery.retire(*self.recovered_from)
                self.recovered_from = None
        except OSError as exc:
            self.status.set(f"未能清除本机恢复草稿。{exc}")
        self.recovery_saved = None

    def open_recovery(self, startup=False):
        drafts = self.recovery.drafts()
        if not drafts:
            if not startup:
                self.status.set("没有可恢复的草稿。")
            return
        if startup and not messagebox.askyesno("恢复未保存的草稿", "找到自动保存的草稿。现在打开一份吗？",
                                              parent=self.root):
            return
        if startup and len(drafts) == 1:
            path = drafts[0]
        else:
            chosen = filedialog.askopenfilename(parent=self.root, title="恢复草稿", initialdir=self.recovery.folder,
                                                filetypes=[("行间批注恢复草稿", "*" + DRAFT_SUFFIX)])
            if not chosen:
                return
            path = Path(chosen)
        if path == self.recovery.path or (self.recovered_from and path == self.recovered_from[0]):
            self.status.set("这份恢复草稿已经在当前窗口中打开。")
            return
        try:
            doc, name, fingerprint = Recovery.load(path)
        except (OSError, ValueError, RecursionError) as exc:
            messagebox.showerror("恢复失败", str(exc), parent=self.root)
        else:
            if self.safe_to_leave():
                owned_draft = (path, fingerprint) if path in drafts else None
                self.set_document(doc, name=name, recovered=True, recovered_from=owned_draft)
                self.status.set("已打开恢复草稿。用「保存项目」另存一份。")

    def keep_preapply(self):
        try:
            self.recovery.before_apply(self.name, self.path, self.doc)
        except OSError as exc:
            messagebox.showerror("无法创建应用前快照", f"批注仍保留。{exc}", parent=self.root)
            return False
        return True

    def open_backup(self):
        self.open_project_copy("打开保存备份", self.path.parent if self.path else None, "*.ireview.bak")

    def open_preapply(self):
        if self.recovery.checkpoints.is_dir():
            self.open_project_copy("打开应用前快照", self.recovery.checkpoints, "*.ireview")
        else:
            self.status.set("本机还没有应用前快照。")

    def open_project_copy(self, title, directory, pattern):
        chosen = filedialog.askopenfilename(parent=self.root, title=title, initialdir=directory,
                                            filetypes=[("行间批注项目副本", pattern)])
        if not chosen:
            return
        path = Path(chosen)
        try:
            doc = Document.load(path)
        except (OSError, ValueError, RecursionError) as exc:
            messagebox.showerror("打开副本失败", str(exc), parent=self.root)
        else:
            if self.safe_to_leave():
                name = path.with_suffix("").name if path.suffix == ".bak" else path.name
                self.set_document(doc, name=name, recovered=True)
                self.status.set("已打开项目副本。用「保存项目」另存一份。")

    def set_document(self, doc, path=None, name=None, *, recovered=False, recovered_from=None):
        self.clear_recovery()
        self.recovery = Recovery(RECOVERY_DIR)
        self.recovered_from = recovered_from
        self.doc = doc
        self.path = path
        self.name = name or (path.name if path else "未命名")
        self.active = None
        self.reanchor_target = None
        self.saved = None if recovered else doc.serialize()
        self.expanded.clear()
        self.hidden_roots.clear()
        self.visible_legacy.clear()
        self.undo.clear()
        self.redo.clear()
        self.last_edit = (None, 0)
        if self.auto_latest.get():
            self.select_latest_globally()
        self.body.show()
        self.refresh()
        self.body.focus_set()

    def new(self):
        if self.safe_to_leave():
            self.set_document(Document())
            self.status.set("选中正文后按 Ctrl+M 添加批注。")

    def open_sample(self):
        if self.safe_to_leave():
            sample = HERE / "示例.ireview"
            if FROZEN:
                adjacent = Path(sys.executable).resolve().with_name(sample.name)
                if adjacent.is_file():
                    sample = adjacent
            self.load_path(sample, sample=True)

    def open_dialog(self):
        path = filedialog.askopenfilename(parent=self.root, title="打开项目或文稿", filetypes=[*FILE_TYPES, WORD_FILE_TYPE])
        if path and self.safe_to_leave():
            self.load_path(Path(path))

    def load_path(self, path, sample=False):
        try:
            if path.suffix.lower() == PROJECT:
                self.set_document(Document.load(path), None if sample else path, "示例文稿" if sample else None)
                if sample:
                    self.status.set("示例从操作说明开始。向下滚动可试用下划线和三类文稿。")
                else:
                    self.status.set("双击下划线显示或隐藏批注，双击行间批注文字可编辑。")
            elif path.suffix.lower() in (".txt", ".md"):
                doc, encoding = load_plain(path)
                self.set_document(doc, name=path.name)
                self.status.set(f"已按 {encoding} 导入。保存项目可保留批注层级。")
            elif path.suffix.lower() == ".docx":
                doc = load_docx(path)
                self.set_document(doc, name=path.name)
                archived = f" {len(doc.archive)} 条无选区的批注可在归档查看。" if doc.archive else ""
                self.status.set(f"已导入 Word 正文和 {len(doc.reviews)} 条一级批注。{archived}")
            else:
                raise ValueError("请选择 .ireview、.txt、.md 或 .docx 文件。")
        except (OSError, ValueError, UnicodeError) as exc:
            messagebox.showerror("打开失败", str(exc), parent=self.root)

    def save(self, save_as=False):
        path = self.path
        if not path or save_as:
            default = Path(self.name).stem if self.name != "未命名" else "文稿"
            chosen = filedialog.asksaveasfilename(parent=self.root, title="保存项目", defaultextension=PROJECT,
                                                  initialfile=default + PROJECT, filetypes=FILE_TYPES[:1])
            if not chosen:
                return False
            path = Path(chosen)
        if path.suffix.lower() != PROJECT:
            messagebox.showerror("保存失败", "项目文件须使用 .ireview 扩展名。", parent=self.root)
            return False
        snapshot = self.doc.serialize()
        try:
            save_with_backup(path, snapshot)
        except OSError as exc:
            messagebox.showerror("保存失败", str(exc), parent=self.root)
            return False
        self.path = path
        self.name = path.name
        self.saved = snapshot
        self.clear_recovery()
        self.last_edit = (None, 0)
        self.refresh()
        self.status.set(f"已保存 {path.name}。")
        return True

    def export(self, as_word=False, with_comments=False):
        default = Path(self.name).stem if self.name != "未命名" else "文稿"
        if with_comments:
            default += "-含批注"
        filetypes = [WORD_FILE_TYPE] if as_word else FILE_TYPES[1:]
        chosen = filedialog.asksaveasfilename(parent=self.root, title="导出当前正文",
                                              defaultextension=".docx" if as_word else ".txt",
                                              initialfile=default, filetypes=filetypes)
        if not chosen:
            return
        path = Path(chosen)
        try:
            if as_word:
                if path.suffix.lower() != ".docx":
                    raise ValueError("Word 导出须使用 .docx 扩展名。")
                export_docx(path, self.doc.text, self.doc.reviews if with_comments else ())
            elif path.suffix.lower() in (".txt", ".md"):
                write_atomic(path, self.doc.text)
            else:
                raise ValueError("正文导出支持 .txt 或 .md 扩展名。")
        except (OSError, ValueError) as exc:
            messagebox.showerror("导出失败", str(exc), parent=self.root)
            return
        self.status.set(f"已导出{('含批注的 Word 文稿' if with_comments else '正文')} {path.name}。")

    def export_agent_snapshot(self):
        default = Path(self.name).stem + "-审阅快照"
        chosen = filedialog.asksaveasfilename(parent=self.root, title="导出 Agent 审阅快照",
                                              defaultextension=".json", initialfile=default,
                                              filetypes=[("Agent 审阅快照", "*.json")])
        if not chosen:
            return
        path = Path(chosen)
        try:
            if path.suffix.lower() != ".json":
                raise ValueError("Agent 审阅快照须使用 .json 扩展名。")
            write_atomic(path, json.dumps(inspect_project(self.doc), ensure_ascii=False, indent=2) + "\n")
        except (OSError, ValueError, RecursionError) as exc:
            messagebox.showerror("导出快照失败", str(exc), parent=self.root)
            return
        self.status.set(f"已导出 Agent 审阅快照 {path.name}。")

    def import_agent_suggestions(self):
        chosen = filedialog.askopenfilename(parent=self.root, title="导入 Agent 建议",
                                            filetypes=[("Agent 建议", "*.json")])
        if not chosen:
            return
        try:
            batch = json.loads(Path(chosen).read_text(encoding="utf-8-sig"))
            updated, author, count = prepare_suggestions(self.doc, batch)
        except (OSError, ValueError, RecursionError) as exc:
            messagebox.showerror("无法导入 Agent 建议", str(exc), parent=self.root)
            return
        self.install_agent_suggestions(updated, author, count)

    def install_agent_suggestions(self, updated, author, count):
        self.remember()
        self.doc = updated
        self.redraw()
        self.status.set(f"已导入 {count} 条「{author}」建议。已有批注的新建议可在版本菜单查看。")

    def open_mcp_inbox(self):
        if not self.path:
            messagebox.showinfo("MCP 待审建议", "请先将当前文稿保存成 .ireview，再把文件路径交给 Codex。",
                                parent=self.root)
            return
        window = tk.Toplevel(self.root, bg=PAPER)
        window.title("MCP 待审建议")
        window.geometry("680x490")
        window.minsize(490, 340)
        window.transient(self.root)
        frame = tk.Frame(window, bg=PAPER, padx=14, pady=12)
        frame.pack(fill="both", expand=True)
        tk.Label(frame, text=self.path.name, anchor="w", bg=PAPER, fg=INK).pack(fill="x", pady=(0, 8))
        table_frame = tk.Frame(frame, bg=PAPER)
        table_frame.pack(fill="x")
        table = ttk.Treeview(table_frame, columns=("time", "status"), height=6, selectmode="browse")
        table.heading("#0", text="作者及建议数")
        table.heading("time", text="提交时间")
        table.heading("status", text="状态")
        table.column("#0", width=230)
        table.column("time", width=130, stretch=False)
        table.column("status", width=105, stretch=False)
        table.pack(side="left", fill="x", expand=True)
        table_scroll = ttk.Scrollbar(table_frame, command=table.yview)
        table_scroll.pack(side="right", fill="y")
        table.configure(yscrollcommand=table_scroll.set)
        detail_frame = tk.Frame(frame, bg=PAPER)
        detail_frame.pack(fill="both", expand=True, pady=8)
        details = tk.Text(detail_frame, height=8, wrap="char", bg=CARD, fg=INK, padx=10, pady=8, state="disabled")
        details.pack(side="left", fill="both", expand=True)
        scroll = ttk.Scrollbar(detail_frame, command=details.yview)
        scroll.pack(side="right", fill="y")
        details.configure(yscrollcommand=scroll.set)
        actions = tk.Frame(frame, bg=PAPER)
        actions.pack(fill="x")
        self.button(actions, "刷新", lambda: refresh()).pack(side="left")
        self.button(actions, "关闭", window.destroy).pack(side="right")
        accept = self.button(actions, "导入选中批次", lambda: accept_batch(), primary=True)
        accept.pack(side="right", padx=(0, 7))
        records = {}
        base = project_token(self.doc)

        def selected():
            index = table.selection()
            return (index[0], records[index[0]]) if index else (None, None)

        def preview(_event=None):
            _, batch = selected()
            details.configure(state="normal")
            details.delete("1.0", "end")
            if batch is None:
                details.insert("1.0", "当前项目没有待审建议。Codex 提交后可在此刷新。")
            elif batch.get("base") != base:
                details.insert("1.0", "文稿已有变化。保存当前项目，再让 Codex 重新读取并提交建议。\n\n")
            if batch:
                for index, entry in enumerate(batch["suggestions"], start=1):
                    if not isinstance(entry, dict):
                        continue
                    replacement = "删除原文" if entry.get("delete_empty") else entry.get("proposal", "")
                    details.insert("end", f"{index}. {entry.get('original', '')}\n"
                                          f"{entry.get('note', '')}\n{replacement}\n\n")
            details.configure(state="disabled")
            accept.configure(state="normal" if batch and batch.get("base") == base else "disabled")

        def refresh():
            nonlocal base
            base = project_token(self.doc)
            records.clear()
            table.delete(*table.get_children())
            for timestamp, identifier, batch in pending_batches(INBOX_DIR, self.path, self.doc.mcp_imports):
                records[identifier] = batch
                ready = batch["base"] == base
                table.insert("", "end", iid=identifier, text=f"{batch['author']} · {len(batch['suggestions'])} 条",
                             values=(timestamp_label(timestamp.isoformat()), "待导入" if ready else "文稿已变化"))
            if records:
                table.selection_set(next(iter(records)))
            preview()

        def accept_batch():
            identifier, batch = selected()
            if not batch:
                return
            try:
                updated, author, count = prepare_suggestions(self.doc, batch)
            except (ValueError, RecursionError) as exc:
                messagebox.showerror("无法导入 MCP 建议", str(exc), parent=window)
                return
            updated.mcp_imports.add(identifier)
            window.destroy()
            self.install_agent_suggestions(updated, author, count)

        table.bind("<<TreeviewSelect>>", preview)
        window.bind("<Escape>", self.shortcut(window.destroy))
        window.grab_set()
        refresh()
        table.focus_set()

    def close(self):
        if self.safe_to_leave():
            self.clear_recovery()
            self.root.destroy()


def main():
    root = tk.Tk()
    editor = Editor(root)
    if len(sys.argv) > 1:
        root.update()
        root.after_idle(lambda: editor.load_path(Path(sys.argv[1])))
    else:
        root.after_idle(lambda: editor.open_recovery(startup=True))
    root.mainloop()


if __name__ == "__main__":
    main()

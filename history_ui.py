"""Search and inspect attributed review versions."""

from dataclasses import dataclass
from datetime import date, datetime, time, timedelta, timezone
import tkinter as tk
from tkinter import ttk

from model import ArchivedReview, Review, Revision, version_number, versions_of
from paper_menu import HOVER, INK, PAPER


@dataclass(frozen=True)
class Match:
    item: Review | ArchivedReview
    revision: Revision
    excerpt: str
    number: int
    current: bool
    active: bool
    branch: str = ""


def review_sources(doc, visible=True, *, include_alternatives=False, branch=""):
    for item, _, _ in doc.tree():
        yield from version_sources(doc.text[item.start:item.end], item, visible, include_alternatives, branch)
    for item in doc.archive:
        yield from version_sources(item.excerpt, item, False, include_alternatives, branch)


def version_sources(excerpt, item, visible, include_alternatives, branch):
    yield item, excerpt, visible, branch
    if item.draft:
        yield from review_sources(item.draft, visible, include_alternatives=include_alternatives, branch=branch)
    if include_alternatives and item.versions:
        for number, revision in enumerate(versions_of(item), start=1):
            if number != version_number(item) and revision.draft:
                label = f"「{excerpt}」第 {number} 版"
                location = f"{branch} → {label}" if branch else label
                yield from review_sources(revision.draft, False, include_alternatives=True, branch=location)


def parse_bound(value, *, end=False):
    value = value.strip()
    if not value:
        return None, False
    if len(value) == 10:
        day = date.fromisoformat(value)
        if end:
            day += timedelta(days=1)
        return datetime.combine(day, time.min).astimezone(), end
    return datetime.fromisoformat(value).astimezone(), False


def find_versions(doc, author="", start="", end="", review_id=None):
    try:
        first, _ = parse_bound(start)
        last, exclusive = parse_bound(end, end=True)
    except (ValueError, OverflowError, OSError) as exc:
        raise ValueError("请输入有效日期，如 2026-12-05，或补上 14:30 指定时间。") from exc
    if first and last and (first > last or (exclusive and first == last)):
        raise ValueError("开始时间须早于结束时间。")
    username = author.strip().casefold()
    results = []
    for item, excerpt, active, branch in review_sources(doc, include_alternatives=review_id is None):
        if review_id and item.id != review_id:
            continue
        versions = versions_of(item)
        first_number = (item.applied_version or 1) if isinstance(item, ArchivedReview) else 1
        for index, revision in enumerate(versions, start=first_number):
            if username not in revision.author.casefold():
                continue
            instant = datetime.fromisoformat(revision.timestamp) if revision.timestamp else None
            if (first and (instant is None or instant < first)
                    or last and (instant is None or instant > last or (exclusive and instant == last))):
                continue
            results.append((instant or datetime.min.replace(tzinfo=timezone.utc),
                            Match(item, revision, excerpt, index, index == version_number(item), active, branch)))
    return [match for _, match in sorted(results, key=lambda pair: pair[0], reverse=True)]


def timestamp_label(value):
    if not value:
        return "时间未知"
    instant = datetime.fromisoformat(value)
    try:
        instant = instant.astimezone()
    except (OverflowError, OSError, ValueError):
        pass
    return instant.strftime("%Y-%m-%d %H:%M:%S")


def open_history(editor, review_id=None):
    window = tk.Toplevel(editor.root)
    window.title("当前批注版本" if review_id else "查找批注与版本")
    window.geometry("850x555")
    window.minsize(690, 410)
    window.transient(editor.root)
    style = ttk.Style(window)
    style.configure("ReviewHistory.TFrame", background=PAPER)
    style.configure("ReviewHistory.TLabel", background=PAPER, foreground=INK)
    style.configure("ReviewHistory.Treeview", background="#fffaf0", fieldbackground="#fffaf0", foreground=INK)
    style.map("ReviewHistory.Treeview", background=[("selected", HOVER)], foreground=[("selected", INK)])
    layout = ttk.Frame(window, padding=12, style="ReviewHistory.TFrame")
    layout.pack(fill="both", expand=True)
    layout.columnconfigure(0, weight=1)
    layout.rowconfigure(1, weight=2)
    layout.rowconfigure(2, weight=3)

    filters = ttk.Frame(layout, style="ReviewHistory.TFrame")
    filters.grid(row=0, column=0, columnspan=2, sticky="ew", pady=(0, 8))
    inputs = []
    for caption in ("用户名", "开始时间", "结束时间"):
        ttk.Label(filters, text=caption, style="ReviewHistory.TLabel").pack(side="left", padx=(0, 5))
        entry = ttk.Entry(filters, width=15)
        entry.pack(side="left", padx=(0, 10))
        inputs.append(entry)
    ttk.Button(filters, text="查找", command=lambda: search()).pack(side="left")
    ttk.Label(layout, text="日期示例 2026-12-05，或输入 2026-12-05 14:30", style="ReviewHistory.TLabel").grid(
        row=4, column=0, columnspan=2, sticky="w", pady=(5, 0)
    )

    table = ttk.Treeview(layout, columns=("author", "time", "version"), selectmode="browse",
                         height=7, style="ReviewHistory.Treeview")
    table.heading("#0", text="对应选区")
    table.column("#0", width=200)
    for name, caption, width in (("author", "用户名", 115), ("time", "时间（本地）", 185), ("version", "版本", 120)):
        table.heading(name, text=caption)
        table.column(name, width=width, stretch=False)
    table.grid(row=1, column=0, sticky="nsew")
    scroll = ttk.Scrollbar(layout, orient="vertical", command=table.yview)
    scroll.grid(row=1, column=1, sticky="ns")
    table.configure(yscrollcommand=scroll.set)
    detail = tk.Text(layout, height=8, wrap="char", padx=8, pady=7, bg="#fffaf0", fg=INK, state="disabled")
    detail.grid(row=2, column=0, sticky="nsew", pady=9)
    detail_scroll = ttk.Scrollbar(layout, orient="vertical", command=detail.yview)
    detail_scroll.grid(row=2, column=1, sticky="ns", pady=9)
    detail.configure(yscrollcommand=detail_scroll.set)
    actions = ttk.Frame(layout, style="ReviewHistory.TFrame")
    actions.grid(row=3, column=0, columnspan=2, sticky="ew")
    status = tk.StringVar(window)
    ttk.Label(actions, textvariable=status, style="ReviewHistory.TLabel").pack(side="left")
    locate = ttk.Button(actions, text="在正文中定位", command=lambda: go())
    locate.pack(side="right")
    edit = ttk.Button(actions, text="基于此版编辑", command=lambda: go(revise=True))
    edit.pack(side="right", padx=8)
    switch = ttk.Button(actions, text="切换到此版本", command=lambda: go(switch_version=True))
    switch.pack(side="right")
    matches = []

    def selected():
        return matches[int(table.selection()[0])] if table.selection() else None

    def show_detail(_event=None):
        match = selected()
        detail.configure(state="normal")
        detail.delete("1.0", "end")
        if match:
            item = match.revision
            suggestion = item.proposal or ("（删除原文）" if item.delete_empty else "（未填写）")
            children = sum(1 for _, _, active, _ in review_sources(item.draft) if active) if item.draft else 0
            location = f"所属历史版本\n{match.branch}\n\n" if match.branch else ""
            detail.insert("1.0", f"{location}原文\n{match.excerpt}\n\n批注\n{item.note}\n\n修改稿\n{suggestion}\n\n子批注 {children} 条")
        detail.configure(state="disabled")
        state = "normal" if match and match.active else "disabled"
        locate.configure(state=state)
        edit.configure(state=state)
        switch.configure(state="normal" if match and match.active and not match.current else "disabled")

    def search(_event=None):
        try:
            results = find_versions(editor.doc, *(entry.get() for entry in inputs), review_id=review_id)
        except ValueError as exc:
            status.set(str(exc))
            return "break"
        matches[:] = results
        table.delete(*table.get_children())
        for index, match in enumerate(matches):
            state = "历史分支" if match.branch else ("归档" if not match.active else ("当前" if match.current else "历史"))
            table.insert("", "end", iid=str(index), text=editor.tree_excerpt(match.excerpt),
                         values=(match.revision.author or "未署名", timestamp_label(match.revision.timestamp),
                                 f"第 {match.number} 版 · {state}"))
        if matches:
            table.selection_set("0")
        status.set(f"找到 {len(matches)} 个版本。")
        show_detail()
        return "break"

    def go(_event=None, *, revise=False, switch_version=False):
        match = selected()
        if match and match.active:
            row = editor.locate(match.item.id)
            if row:
                window.destroy()
                if switch_version:
                    editor.switch_review_version(match.item.id, match.number)
                else:
                    editor.activate(match.item.id)
                    if revise:
                        item, _, _, doc, _ = row
                        editor.edit_review(doc, item, item.start, item.end, source_version=match.revision)

    table.bind("<<TreeviewSelect>>", show_detail)
    table.bind("<Double-1>", go)
    table.bind("<Return>", go)
    for entry in inputs:
        entry.bind("<Return>", search)
    window.bind("<Escape>", lambda _event: window.destroy())
    window.grab_set()
    search()
    (table if review_id else inputs[0]).focus_set()

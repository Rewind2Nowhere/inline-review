"""Measure typing, splitting a paragraph, and undo in annotated manuscripts."""

from statistics import median
from time import perf_counter
import tkinter as tk

from app import Editor
from model import Document


def benchmark(app, paragraphs):
    paragraph = "编辑示例正文。" * 20
    doc = Document((paragraph + "\n") * paragraphs)
    for number in range(paragraphs):
        start = number * (len(paragraph) + 1) + 20
        review = doc.add(start, start + 4)
        review.note = "核对这句用词"
        review.proposal = "建议改文"
    start = perf_counter()
    app.set_document(doc)
    app.root.update_idletasks()
    opening = perf_counter() - start
    edits = []
    for _ in range(5):
        start = perf_counter()
        app.body.insert("1.0", "字")
        app.root.update_idletasks()
        edits.append(perf_counter() - start)
    start = perf_counter()
    app.body.insert("1.7", "\n")
    app.root.update_idletasks()
    split = perf_counter() - start
    start = perf_counter()
    app.undo_edit()
    app.root.update_idletasks()
    undo = perf_counter() - start
    print(f"{len(doc.text):,} 字符、{paragraphs} 条批注，打开 {opening:.3f} 秒，"
          f"单字输入中位 {median(edits):.3f} 秒，拆段 {split:.3f} 秒，撤销拆段 {undo:.3f} 秒")


if __name__ == "__main__":
    root = tk.Tk()
    app = Editor(root)
    root.update()
    try:
        for size in (20, 180, 720):
            benchmark(app, size)
    finally:
        root.destroy()

"""A Tk menu whose popup is drawn with the editor's paper palette."""

import tkinter as tk


PAPER = "#fff1d1"
HOVER = "#e8cda7"
EDGE = "#bd9c71"
INK = "#3c2d21"
DISABLED = "#82796e"


class PaperMenu(tk.Menu):
    def __init__(self, master, *, persistent=False, scrollable=False):
        super().__init__(master, tearoff=False)
        self.persistent = persistent
        self.scrollable = scrollable
        self.popup = None

    def tk_popup(self, x, y, entry=""):
        root = self.master.winfo_toplevel()
        previous = getattr(root, "paper_popup", None)
        if previous:
            previous.close_popup(restore_focus=False)
        root.paper_popup = self
        self.previous_focus = root.focus_get()
        self.previous_grab = root.grab_current()
        window = self.popup = tk.Toplevel(root, bg=EDGE)
        window.withdraw()
        window.overrideredirect(True)
        window.transient(root)
        last = self.index("end")
        canvas = None
        if self.scrollable and last is not None and last >= 10:
            frame = tk.Frame(window, bg=PAPER)
            frame.pack(fill="both", expand=True, padx=1, pady=1)
            canvas = tk.Canvas(frame, bg=PAPER, highlightthickness=0)
            canvas.pack(side="left", fill="both", expand=True)
            scroll = tk.Scrollbar(frame, command=canvas.yview)
            scroll.pack(side="right", fill="y")
            canvas.configure(yscrollcommand=scroll.set)
            panel = tk.Frame(canvas, bg=PAPER, padx=3, pady=4)
            canvas.create_window(0, 0, anchor="nw", window=panel)
            window.bind("<MouseWheel>", lambda event: canvas.yview_scroll(-int(event.delta / 120), "units"))
        else:
            panel = tk.Frame(window, bg=PAPER, padx=3, pady=4)
            panel.pack(fill="both", expand=True, padx=1, pady=1)
        rows = {}
        enabled = []
        active = None

        def highlight(index):
            nonlocal active
            for key, row in rows.items():
                color = HOVER if index == key else PAPER
                row.configure(bg=color)
                for label in row.winfo_children():
                    label.configure(bg=color)
            active = index

        def choose(index):
            self.close_popup(dispose=False)
            try:
                self.invoke(index)
            finally:
                if not self.persistent and self.winfo_exists():
                    self.destroy()

        def move(step):
            if enabled:
                selected = ((enabled.index(active) + step) % len(enabled) if active in enabled
                            else (0 if step > 0 else -1))
                focus_row(enabled[selected])
            return "break"

        def focus_row(index):
            highlight(index)
            if canvas:
                row = rows[index]
                start = row.winfo_y()
                end = start + row.winfo_height()
                top = canvas.canvasy(0)
                height = canvas.winfo_height()
                if start < top:
                    canvas.yview_moveto(start / panel.winfo_height())
                elif end > top + height:
                    canvas.yview_moveto((end - height) / panel.winfo_height())

        def keyboard_choose(_event):
            if active is not None:
                choose(active)
            return "break"

        def is_inside(event):
            left, top = window.winfo_rootx(), window.winfo_rooty()
            return (left <= event.x_root < left + window.winfo_width()
                    and top <= event.y_root < top + window.winfo_height())

        def outside(event):
            if not is_inside(event):
                hit = root.winfo_containing(event.x_root, event.y_root)
                self.close_popup()
                if event.num == 1 and getattr(hit, "paper_dropdown", False) and hit is not self.master:
                    root.after_idle(hit.invoke)
                return "break"

        for index in range(last + 1 if last is not None else 0):
            if self.type(index) == "separator":
                tk.Frame(panel, height=1, bg=EDGE).pack(fill="x", padx=7, pady=4)
                continue
            row = tk.Frame(panel, bg=PAPER)
            row.pack(fill="x")
            rows[index] = row
            available = self.entrycget(index, "state") != "disabled"
            if available:
                enabled.append(index)
            foreground = INK if available else DISABLED
            tk.Label(row, text=self.entrycget(index, "label"), bg=PAPER, fg=foreground,
                     anchor="w", padx=10, pady=4).pack(side="left")
            accelerator = self.entrycget(index, "accelerator")
            if self.type(index) == "checkbutton":
                checked = str(self.getvar(self.entrycget(index, "variable"))) == self.entrycget(index, "onvalue")
                accelerator = "✓" if checked else "□"
            if accelerator:
                tk.Label(row, text=accelerator, bg=PAPER, fg=foreground, anchor="e", padx=10).pack(side="right")
            for widget in (row, *row.winfo_children()):
                widget.bind("<Enter>", lambda _event, item=index if available else None: highlight(item))
                if available:
                    widget.bind("<ButtonRelease-1>", lambda _event, item=index: choose(item))

        window.bind("<Escape>", lambda _event: self.close_popup())
        window.bind("<Up>", lambda _event: move(-1))
        window.bind("<Down>", lambda _event: move(1))
        window.bind("<Home>", lambda _event: focus_row(enabled[0]) if enabled else None)
        window.bind("<End>", lambda _event: focus_row(enabled[-1]) if enabled else None)
        window.bind("<Return>", keyboard_choose)
        window.bind("<space>", keyboard_choose)
        window.bind("<ButtonPress-1>", outside)
        window.bind("<ButtonPress-3>", outside)
        window.bind("<Leave>", lambda event: None if is_inside(event) else highlight(None))
        window.update_idletasks()
        if canvas:
            width, height = panel.winfo_reqwidth(), panel.winfo_reqheight()
            canvas.configure(width=min(width, window.winfo_screenwidth() - 45),
                             height=min(height, window.winfo_screenheight() // 2),
                             scrollregion=(0, 0, width, height))
            window.update_idletasks()
        left = max(0, min(x, window.winfo_screenwidth() - window.winfo_reqwidth() - 6))
        top = max(0, min(y, window.winfo_screenheight() - window.winfo_reqheight() - 8))
        window.geometry(f"+{left}+{top}")
        window.deiconify()
        window.update_idletasks()
        if entry != "" and self.index(entry) in enabled:
            focus_row(self.index(entry))
        window.grab_set()
        window.focus_force()

    def close_popup(self, *, dispose=True, restore_focus=True):
        if self.popup is None:
            return
        window, self.popup = self.popup, None
        root = self.master.winfo_toplevel()
        if getattr(root, "paper_popup", None) is self:
            root.paper_popup = None
        window.destroy()
        if self.previous_grab and self.previous_grab.winfo_exists():
            self.previous_grab.grab_set()
        if restore_focus and self.previous_focus and self.previous_focus.winfo_exists():
            self.previous_focus.focus_set()
        if dispose and not self.persistent:
            self.destroy()

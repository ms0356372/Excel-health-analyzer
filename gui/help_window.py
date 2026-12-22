"""Offline, modeless help for the analyses in the registry."""
from __future__ import annotations

import tkinter as tk
from tkinter import font, ttk

from config.registry import registry
from gui.calculation_help import GUIDES, NOT_CONFIGURED, initial_key


def bulb_icon(parent: tk.Misc) -> tk.PhotoImage | None:
    # A small embedded bitmap avoids depending on Windows emoji font support.
    try:
        image = tk.PhotoImage(master=parent, width=16, height=16)
        for y, (left, right) in enumerate(((6, 10), (4, 12), (3, 13), (3, 13), (3, 13),
                                           (3, 13), (4, 12), (5, 11), (5, 11)), 1):
            image.put("#995900", to=(left, y, right, y + 1))
            if y > 1:
                image.put("#ffce45", to=(left + 1, y, right - 1, y + 1))
        image.put("#fff9d0", to=(5, 3, 7, 5))
        for y in (10, 12):
            image.put("#485b6d", to=(5, y, 11, y + 1))
        image.put("#485b6d", to=(7, 13, 9, 15))
        return image
    except tk.TclError:
        return None


class HelpWindow(tk.Toplevel):
    def __init__(self, parent: tk.Tk, selected: list[str]):
        super().__init__(parent)
        self.title("計算說明與注意事項")
        self.minsize(420, 300)
        self.bind("<Escape>", lambda _: self.destroy())
        self.columnconfigure(0, weight=1)
        self.rowconfigure(1, weight=1)
        self.items = registry.all()
        self.expanded = False

        top = ttk.Frame(self, padding=(16, 14))
        top.grid(row=0, column=0, sticky="ew")
        ttk.Label(top, text="分析項目").pack(side="left", padx=(0, 10))
        self.selector = ttk.Combobox(top, state="readonly", values=[a.name for a in self.items])
        self.selector.pack(side="left", fill="x", expand=True)
        self.selector.current([a.key for a in self.items].index(initial_key(selected)))
        self.selector.bind("<<ComboboxSelected>>", self._select)

        body = ttk.Frame(self)
        body.grid(row=1, column=0, sticky="nsew")
        self.content = tk.Text(
            body, wrap="char", padx=18, pady=12, spacing1=3, spacing3=3,
            font="TkDefaultFont", background="white", foreground="#1b2c3a",
            relief="flat", highlightthickness=0, width=1, height=1,
        )
        scroll = ttk.Scrollbar(body, command=self.content.yview)
        scroll.pack(side="right", fill="y")
        self.content.configure(yscrollcommand=scroll.set)
        self.content.pack(side="left", fill="both", expand=True)
        self.bold = font.nametofont("TkDefaultFont", root=self).copy()
        self.bold.configure(weight="bold")
        self.content.tag_configure("heading", font=self.bold, foreground="#075f68", spacing1=9)
        self.content.tag_configure("important", font=self.bold, background="#fff1c4",
                                   foreground="#643d00", spacing1=5, spacing3=5)
        bottom = ttk.Frame(self, padding=(16, 12))
        bottom.grid(row=2, column=0, sticky="ew")
        self.toggle = ttk.Button(bottom, command=self._toggle)
        self.close_button = ttk.Button(bottom, text="關閉", command=self.destroy)
        self.close_button.pack(side="right")
        width = max(740, self.bold.measure("分") * 48 + 70)
        height = max(520, self.bold.metrics("linespace") * 18 + 160)
        self.geometry(f"{min(width, self.winfo_screenwidth() - 50)}x{min(height, self.winfo_screenheight() - 90)}")
        self._select()
        self.selector.focus_set()

    def _select(self, event=None) -> None:
        self.expanded = False
        self._render()

    def _toggle(self) -> None:
        self.expanded = not self.expanded
        self._render()

    def _render(self) -> None:
        item = self.items[self.selector.current()]
        text = self.content
        text.configure(state="normal")
        text.delete("1.0", "end")
        if item.key not in GUIDES:
            text.insert("end", NOT_CONFIGURED)
            self.toggle.pack_forget()
        else:
            guide = GUIDES[item.key]()
            self.toggle.configure(text="收合詳細計分對照" if self.expanded else "展開詳細計分對照")
            self.toggle.pack(side="left")
            text.insert("end", "使用模板　", "heading")
            text.insert("end", "、".join(item.required_templates) + "\n")
            text.insert("end", "計算方式\n", "heading")
            if guide.important:
                text.insert("end", guide.important + "\n", "important")
            text.insert("end", guide.method + "\n")
            text.insert("end", "注意事項\n", "heading")
            text.insert("end", guide.notes)
            if self.expanded:
                text.insert("end", "\n")
                text.mark_set("details", "end-1c")
                text.mark_gravity("details", "left")
                text.insert("end", "詳細計分對照\n", "heading")
                text.insert("end", guide.details)
        text.configure(state="disabled")
        text.yview("details" if self.expanded else "1.0")

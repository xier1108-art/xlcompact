"""정리 실행 중 진행률과 파일별 상태를 보여주는 화면."""
from __future__ import annotations

import tkinter as tk
from tkinter import ttk


class RunFrame(ttk.Frame):
    def __init__(self, parent, controller):
        super().__init__(parent, padding=16)
        self.controller = controller
        self.row_widgets: dict[str, ttk.Label] = {}

        ttk.Label(self, text="처리 중...", font=("맑은 고딕", 11, "bold")).pack(anchor="w")
        self.progress = ttk.Progressbar(self, mode="determinate")
        self.progress.pack(fill="x", pady=(4, 12))

        list_container = ttk.Frame(self)
        list_container.pack(fill="both", expand=True)
        canvas = tk.Canvas(list_container, height=200, highlightthickness=0)
        scrollbar = ttk.Scrollbar(list_container, orient="vertical", command=canvas.yview)
        self.rows_frame = ttk.Frame(canvas)
        self.rows_frame.bind(
            "<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all"))
        )
        canvas.create_window((0, 0), window=self.rows_frame, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)
        canvas.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")

        self.cancel_button = ttk.Button(self, text="취소", command=self._on_cancel)
        self.cancel_button.pack(anchor="e", pady=(12, 0))

    def start(self, paths: list[str]) -> None:
        for child in self.rows_frame.winfo_children():
            child.destroy()
        self.row_widgets.clear()
        self.progress.config(maximum=max(len(paths), 1), value=0)
        self.cancel_button.config(state="normal")
        for path in paths:
            row = ttk.Frame(self.rows_frame)
            row.pack(fill="x", anchor="w", pady=1)
            ttk.Label(row, text=path, width=50, anchor="w").pack(side="left")
            status_label = ttk.Label(row, text="대기중", foreground="#888888")
            status_label.pack(side="left", padx=(8, 0))
            self.row_widgets[path] = status_label

    def set_status(self, path: str, text: str, color: str = "#000000") -> None:
        label = self.row_widgets.get(path)
        if label:
            label.config(text=text, foreground=color)

    def advance_progress(self) -> None:
        self.progress.config(value=self.progress["value"] + 1)

    def _on_cancel(self) -> None:
        self.cancel_button.config(state="disabled")
        self.controller.cancel_processing()

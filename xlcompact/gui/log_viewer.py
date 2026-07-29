"""처리 로그(.txt)를 읽기 전용으로 보여주는 보조 창."""
from __future__ import annotations

import os
import tkinter as tk
from pathlib import Path
from tkinter import ttk


def show_log_window(parent, log_path: Path) -> None:
    top = tk.Toplevel(parent)
    top.title(f"로그 - {log_path.name}")
    top.geometry("640x480")

    text_frame = ttk.Frame(top)
    text_frame.pack(fill="both", expand=True, padx=8, pady=8)
    text = tk.Text(text_frame, wrap="word")
    scrollbar = ttk.Scrollbar(text_frame, orient="vertical", command=text.yview)
    text.configure(yscrollcommand=scrollbar.set)
    text.pack(side="left", fill="both", expand=True)
    scrollbar.pack(side="right", fill="y")

    try:
        text.insert("1.0", log_path.read_text(encoding="utf-8"))
    except OSError as exc:
        text.insert("1.0", f"로그를 읽을 수 없습니다: {exc}")
    text.config(state="disabled")

    button_row = ttk.Frame(top)
    button_row.pack(fill="x", padx=8, pady=(0, 8))
    ttk.Button(
        button_row, text="파일 위치 열기", command=lambda: os.startfile(log_path.parent)
    ).pack(side="right")

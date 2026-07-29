"""처리 결과(전후 용량, 검증 배지, 로그 보기)를 보여주는 화면."""
from __future__ import annotations

import os
import tkinter as tk
from pathlib import Path
from tkinter import ttk

from xlcompact.gui.log_viewer import show_log_window


class ResultFrame(ttk.Frame):
    def __init__(self, parent, controller):
        super().__init__(parent, padding=16)
        self.controller = controller

        ttk.Label(self, text="처리 결과", font=("맑은 고딕", 11, "bold")).pack(anchor="w")

        list_container = ttk.Frame(self)
        list_container.pack(fill="both", expand=True, pady=(4, 12))
        canvas = tk.Canvas(list_container, height=220, highlightthickness=0)
        scrollbar = ttk.Scrollbar(list_container, orient="vertical", command=canvas.yview)
        self.rows_frame = ttk.Frame(canvas)
        self.rows_frame.bind(
            "<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all"))
        )
        canvas.create_window((0, 0), window=self.rows_frame, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)
        canvas.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")

        self.summary_label = ttk.Label(self, text="", font=("맑은 고딕", 10, "bold"))
        self.summary_label.pack(anchor="w", pady=(0, 8))

        button_row = ttk.Frame(self)
        button_row.pack(fill="x")
        ttk.Button(button_row, text="새 파일 정리하기", command=self._restart).pack(side="left")

    def _restart(self) -> None:
        self.controller.reset()

    def show_results(self, reports: list) -> None:
        for child in self.rows_frame.winfo_children():
            child.destroy()

        total_before = 0
        total_after = 0
        pass_count = 0
        fail_count = 0

        for report in reports:
            row = ttk.Frame(self.rows_frame, relief="groove", borderwidth=1)
            row.pack(fill="x", pady=2, padx=1)

            name = Path(report.input_path).name
            total_before += report.original_size

            if report.error:
                ttk.Label(row, text=f"{name}: 오류 — {report.error}", foreground="#cc0000").pack(
                    side="left", padx=6, pady=4
                )
                fail_count += 1
                continue

            if report.succeeded:
                total_after += report.cleaned_size
                pass_count += 1
                badge_text, badge_color = "통과", "#0a8a0a"
                size_text = (
                    f"{report.original_size:,} -> {report.cleaned_size:,} bytes "
                    f"(-{report.saved_ratio * 100:.1f}%)"
                )
            else:
                total_after += report.original_size
                fail_count += 1
                badge_text, badge_color = "실패 (원본 유지)", "#cc0000"
                size_text = f"{report.original_size:,} bytes (변경 없음)"

            ttk.Label(row, text=name, width=28, anchor="w").pack(side="left", padx=6, pady=4)
            ttk.Label(row, text=size_text, width=32, anchor="w").pack(side="left")
            ttk.Label(row, text=badge_text, foreground=badge_color).pack(side="left", padx=8)

            log_path = self._log_path_for(report)
            if log_path and log_path.exists():
                ttk.Button(
                    row, text="로그 보기", command=lambda p=log_path: show_log_window(self, p)
                ).pack(side="right", padx=4)
            if report.succeeded:
                out_dir = Path(report.output_path).parent
                ttk.Button(
                    row,
                    text="폴더 열기",
                    command=lambda d=out_dir: os.startfile(d),
                ).pack(side="right", padx=4)

        ratio = (1 - total_after / total_before) * 100 if total_before else 0
        self.summary_label.config(
            text=(
                f"총 {len(reports)}개 파일 — 통과 {pass_count}, 실패 {fail_count} | "
                f"전체 {total_before:,} -> {total_after:,} bytes ({ratio:.1f}% 절감)"
            )
        )

    @staticmethod
    def _log_path_for(report) -> Path | None:
        input_path = Path(report.input_path)
        output_dir = Path(report.output_path).parent if report.output_path else input_path.parent
        return output_dir / f"{input_path.stem}_cleaned_log.txt"

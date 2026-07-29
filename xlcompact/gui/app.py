"""Tk 루트와 화면 전환 상태머신. IDLE(드롭) -> DIAGNOSED(진단) -> RUNNING(실행)
-> DONE(결과) 흐름을 관리하고, 각 화면 프레임은 이 App을 controller로 참조한다."""
from __future__ import annotations

import queue
import tkinter as tk
from dataclasses import dataclass
from pathlib import Path
from tkinter import ttk

from xlcompact.diagnosis.profile import ProfileResult, classify
from xlcompact.gui.diagnosis_view import DiagnosisFrame
from xlcompact.gui.drop_zone import DropZoneFrame
from xlcompact.gui.result_view import ResultFrame
from xlcompact.gui.run_view import RunFrame
from xlcompact.gui.worker import PipelineWorker
from xlcompact.pipeline.report import ProcessingReport


@dataclass
class FileEntry:
    path: Path
    profile: ProfileResult | None = None
    included: bool = True


class App:
    def __init__(self, root: tk.Tk):
        self.root = root
        self.root.title("엑셀 압축기")
        self.root.geometry("780x640")
        self.root.minsize(640, 480)

        self.entries: dict[str, FileEntry] = {}
        self.reports: list[ProcessingReport] = []
        self.result_queue: queue.Queue = queue.Queue()
        self.worker: PipelineWorker | None = None

        container = ttk.Frame(root)
        container.pack(fill="both", expand=True)

        self.frames: dict[str, ttk.Frame] = {}
        for cls in (DropZoneFrame, DiagnosisFrame, RunFrame, ResultFrame):
            frame = cls(container, self)
            self.frames[cls.__name__] = frame
            frame.place(relx=0, rely=0, relwidth=1, relheight=1)
        self.show_frame("DropZoneFrame")

    # -- navigation ---------------------------------------------------------
    def show_frame(self, name: str) -> None:
        self.frames[name].tkraise()

    # -- diagnosis stage ------------------------------------------------------
    def add_files(self, paths: list[Path]) -> None:
        for p in paths:
            p = Path(p)
            key = str(p)
            if key in self.entries:
                continue
            entry = FileEntry(path=p)
            try:
                entry.profile = classify(str(p))
            except Exception:
                entry.profile = None
            self.entries[key] = entry

        if self.entries:
            self.frames["DiagnosisFrame"].refresh(list(self.entries.values()))
            self.show_frame("DiagnosisFrame")

    # -- run stage ------------------------------------------------------------
    def start_processing(self, enabled_modules: set[str], included_paths: list[str]) -> None:
        paths = [Path(p) for p in included_paths]
        if not paths:
            return
        self.reports = []
        self.frames["RunFrame"].start([str(p) for p in paths])
        self.show_frame("RunFrame")

        self.worker = PipelineWorker(paths, enabled_modules, None, self.result_queue)
        self.worker.start()
        self.root.after(100, self._poll_queue)

    def cancel_processing(self) -> None:
        if self.worker:
            self.worker.cancel()

    def _poll_queue(self) -> None:
        try:
            while True:
                kind, payload = self.result_queue.get_nowait()
                if kind == "started":
                    _, path = payload
                    self.frames["RunFrame"].set_status(str(path), "처리중", "#0066aa")
                elif kind == "file_done":
                    _, path, report = payload
                    self.reports.append(report)
                    if report.succeeded:
                        self.frames["RunFrame"].set_status(str(path), "완료", "#0a8a0a")
                    else:
                        self.frames["RunFrame"].set_status(str(path), "검증실패", "#cc0000")
                    self.frames["RunFrame"].advance_progress()
                elif kind == "file_error":
                    _, path, err = payload
                    original_size = path.stat().st_size if path.exists() else 0
                    self.reports.append(
                        ProcessingReport(
                            input_path=str(path),
                            output_path=None,
                            original_size=original_size,
                            cleaned_size=None,
                            error=err,
                        )
                    )
                    self.frames["RunFrame"].set_status(str(path), f"오류: {err}", "#cc0000")
                    self.frames["RunFrame"].advance_progress()
                elif kind == "cancelled":
                    if self.reports:
                        self.frames["ResultFrame"].show_results(self.reports)
                        self.show_frame("ResultFrame")
                    else:
                        self.show_frame("DiagnosisFrame")
                    return
                elif kind == "all_done":
                    self.frames["ResultFrame"].show_results(self.reports)
                    self.show_frame("ResultFrame")
                    return
        except queue.Empty:
            pass
        self.root.after(100, self._poll_queue)

    def reset(self) -> None:
        self.entries.clear()
        self.reports = []
        self.show_frame("DropZoneFrame")

"""드래그앤드롭/파일선택/폴더선택으로 xlsx 파일을 받는 첫 화면."""
from __future__ import annotations

import re
import tkinter as tk
import zipfile
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

try:
    from tkinterdnd2 import DND_FILES
except ImportError:  # tkinterdnd2 미설치 환경에서도 버튼 기반 선택은 동작해야 한다
    DND_FILES = None


def _parse_dnd_data(data: str) -> list[str]:
    """Tk의 %D 드롭 데이터는 공백 포함 경로를 {..}로 감싼다."""
    return [m.strip("{}") for m in re.findall(r"\{[^}]*\}|\S+", data)]


def is_valid_xlsx(path: Path) -> bool:
    if path.suffix.lower() != ".xlsx":
        return False
    try:
        with zipfile.ZipFile(path) as zf:
            return "xl/workbook.xml" in zf.namelist()
    except (zipfile.BadZipFile, OSError):
        return False


class DropZoneFrame(ttk.Frame):
    def __init__(self, parent, controller):
        super().__init__(parent, padding=24)
        self.controller = controller

        self.drop_label = tk.Label(
            self,
            text="여기에 xlsx 파일을 끌어다 놓거나\n아래 버튼으로 선택하세요 (여러 개 가능)",
            relief="groove",
            borderwidth=2,
            justify="center",
            padx=40,
            pady=60,
            font=("맑은 고딕", 12),
        )
        self.drop_label.pack(fill="both", expand=True, pady=(0, 12))

        button_row = ttk.Frame(self)
        button_row.pack()
        ttk.Button(button_row, text="파일 선택", command=self._select_files).pack(
            side="left", padx=4
        )
        ttk.Button(button_row, text="폴더 선택", command=self._select_folder).pack(
            side="left", padx=4
        )

        self._setup_dnd()

    def _setup_dnd(self) -> None:
        if DND_FILES is None:
            return
        try:
            self.drop_label.drop_target_register(DND_FILES)
            self.drop_label.dnd_bind("<<Drop>>", self._on_drop)
        except Exception:
            pass  # DnD 초기화 실패해도 버튼 기반 선택은 계속 동작

    def _on_drop(self, event) -> None:
        paths = [Path(p) for p in _parse_dnd_data(event.data)]
        self._submit_paths(paths)

    def _select_files(self) -> None:
        paths = filedialog.askopenfilenames(filetypes=[("Excel 파일", "*.xlsx")])
        self._submit_paths([Path(p) for p in paths])

    def _select_folder(self) -> None:
        folder = filedialog.askdirectory()
        if not folder:
            return
        self._submit_paths(sorted(Path(folder).glob("*.xlsx")))

    def _submit_paths(self, paths: list[Path]) -> None:
        files, skipped = [], []
        for p in paths:
            if p.is_dir():
                continue
            if is_valid_xlsx(p):
                files.append(p)
            else:
                skipped.append(p)
        if skipped:
            names = ", ".join(p.name for p in skipped[:5])
            more = f" 외 {len(skipped) - 5}개" if len(skipped) > 5 else ""
            messagebox.showwarning(
                "일부 파일 제외",
                f"xlsx 형식이 아니거나 손상된 파일은 제외했습니다:\n{names}{more}",
            )
        if files:
            self.controller.add_files(files)

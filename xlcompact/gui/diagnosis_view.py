"""진단 결과(원인 분석 표)와 정리 모듈 체크박스를 보여주는 화면."""
from __future__ import annotations

import tkinter as tk
from tkinter import messagebox, ttk

from xlcompact.diagnosis.profile import MODULE_LABELS

_MODULE_TOOLTIPS = {
    "M1": "삽입된 사진을 1600px/JPEG 품질 80 수준으로 다시 압축합니다. 원본보다 커지면 그대로 둡니다.",
    "M2": "실제 데이터가 있는 범위 밖의 서식만 남은 셀·행을 지워 Ctrl+End 범위를 정리합니다.",
    "M3": "#REF! 오류가 남았거나, 오류는 없어도 어떤 수식도 참조하지 않는 이름정의를 지웁니다.",
    "M4": "완전히 동일한 규칙인데 범위만 쪼개진 조건부서식을 하나로 합칩니다.",
    "M5": "텍스트·채우기·테두리·크기가 전부 없는 빈 도형만 지웁니다. 실제 그림은 건드리지 않습니다.",
    "M6": "피벗 캐시에 저장된 원본 데이터 스냅샷을 비웁니다(다음에 열 때 자동 새로고침).",
    "M7": "어떤 수식·이름정의도 더 이상 참조하지 않는 외부링크의 캐시된 값만 비웁니다. 살아있는 참조는 절대 건드리지 않습니다.",
}


class DiagnosisFrame(ttk.Frame):
    def __init__(self, parent, controller):
        super().__init__(parent, padding=16)
        self.controller = controller
        self.include_vars: dict[str, tk.BooleanVar] = {}
        self.module_vars: dict[str, tk.BooleanVar] = {
            mid: tk.BooleanVar(value=False) for mid in MODULE_LABELS
        }

        ttk.Label(self, text="파일별 진단 결과", font=("맑은 고딕", 11, "bold")).pack(
            anchor="w"
        )

        list_container = ttk.Frame(self)
        list_container.pack(fill="both", expand=True, pady=(4, 12))
        canvas = tk.Canvas(list_container, height=180, highlightthickness=0)
        scrollbar = ttk.Scrollbar(list_container, orient="vertical", command=canvas.yview)
        self.rows_frame = ttk.Frame(canvas)
        self.rows_frame.bind(
            "<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all"))
        )
        canvas.create_window((0, 0), window=self.rows_frame, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)
        canvas.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")

        module_box = ttk.LabelFrame(self, text="정리 모듈 선택")
        module_box.pack(fill="x", pady=(0, 12))
        for mid in ("M1", "M2", "M3", "M4", "M5", "M6", "M7"):
            row = ttk.Frame(module_box)
            row.pack(fill="x", padx=8, pady=2)
            cb = ttk.Checkbutton(row, text=f"{mid} {MODULE_LABELS[mid]}", variable=self.module_vars[mid])
            cb.pack(side="left")
            ttk.Label(row, text=_MODULE_TOOLTIPS[mid], foreground="#666666").pack(
                side="left", padx=(8, 0)
            )

        button_row = ttk.Frame(self)
        button_row.pack(fill="x")
        ttk.Button(button_row, text="파일 추가", command=self._add_more).pack(side="left")
        self.start_button = ttk.Button(
            button_row, text="정리 시작", command=self._start, state="disabled"
        )
        self.start_button.pack(side="right")

    def _add_more(self) -> None:
        self.controller.show_frame("DropZoneFrame")

    def refresh(self, entries) -> None:
        for child in self.rows_frame.winfo_children():
            child.destroy()
        self.include_vars.clear()

        any_default = {mid: False for mid in MODULE_LABELS}

        for entry in entries:
            row = ttk.Frame(self.rows_frame)
            row.pack(fill="x", anchor="w", pady=1)
            var = tk.BooleanVar(value=entry.included)
            self.include_vars[str(entry.path)] = var
            ttk.Checkbutton(row, variable=var, command=self._update_start_state).pack(side="left")
            size_kb = entry.path.stat().st_size / 1024
            evidence = ""
            if entry.profile:
                hits = [m.module_id for m in entry.profile.modules if m.default_on]
                evidence = ", ".join(hits) if hits else "특이사항 없음"
                for m in entry.profile.modules:
                    if m.default_on:
                        any_default[m.module_id] = True
            ttk.Label(row, text=f"{entry.path.name}  ({size_kb:,.0f} KB)").pack(
                side="left", padx=(4, 8)
            )
            ttk.Label(row, text=evidence, foreground="#0066aa").pack(side="left")

        for mid, hit in any_default.items():
            self.module_vars[mid].set(hit)

        self._update_start_state()

    def _update_start_state(self) -> None:
        any_included = any(v.get() for v in self.include_vars.values())
        self.start_button.config(state="normal" if any_included else "disabled")

    def _start(self) -> None:
        enabled_modules = {mid for mid, var in self.module_vars.items() if var.get()}
        included_paths = [
            path_str for path_str, var in self.include_vars.items() if var.get()
        ]
        if not enabled_modules:
            messagebox.showinfo("모듈 선택 필요", "정리할 모듈을 하나 이상 선택해 주세요.")
            return
        self.controller.start_processing(enabled_modules, included_paths)

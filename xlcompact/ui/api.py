"""웹 화면(pywebview)과 정리 파이프라인을 잇는 백엔드.

화면은 xlcompact/ui/web/index.html 한 장이고, 여기의 Api 메서드를 JS에서
`pywebview.api.이름()`으로 부른다. 진단과 정리는 오래 걸릴 수 있으므로 전부
백그라운드 스레드에서 돌리고, 진행 상황은 window.onBackend(event, payload)로
화면에 밀어준다 — 창이 '응답 없음'으로 멈추지 않게 하기 위해서다."""
from __future__ import annotations

import json
import os
import queue
import re
import subprocess
import threading
import uuid
import zipfile
from pathlib import Path

from xlcompact.constants import CLEANED_SUFFIX
from xlcompact.diagnosis.profile import ProfileResult, classify, human_size
from xlcompact.pipeline.orchestrator import FIXED_ORDER, process_file
from xlcompact.pipeline.report import ProcessingReport

# 화면에 보이는 이름과 설명. 내부 모듈 번호(M1 등)는 사용자에게 의미가 없으므로
# 화면에는 이 문구만 쓴다. 순서는 보통 효과가 큰 것부터.
MODULE_UI: dict[str, tuple[str, str]] = {
    "M1": ("그림 줄이기", "셀·메모에 보이는 크기에 맞춰 그림을 줄이고, PNG로 붙여넣은 사진은 JPEG로 바꿉니다. 투명 배경이나 글씨가 있는 그림은 PNG 그대로 둡니다."),
    "M7": ("끊어진 외부 파일 흔적 정리", "예전에 연결했던 다른 엑셀 파일의 흔적 중, 지금 어떤 수식도 쓰지 않는 것만 비웁니다."),
    "M3": ("안 쓰는 이름 정리", "오류(#REF!)가 났거나 어떤 수식도 쓰지 않는 이름정의를 지웁니다."),
    "M8": ("계산 캐시 지우기", "엑셀이 계산 순서를 기억해두는 캐시입니다. 다음에 열 때 엑셀이 자동으로 다시 만듭니다."),
    "M2": ("빈 서식 영역 정리", "데이터가 없는 곳까지 퍼진 서식만 지웁니다. Ctrl+End가 엉뚱한 곳으로 가는 문제도 같이 고쳐집니다."),
    "M6": ("피벗 캐시 비우기", "피벗 테이블이 따로 저장해둔 원본 데이터 사본을 비웁니다. 다음에 열 때 자동으로 새로 고칩니다."),
    "M4": ("중복 조건부서식 합치기", "규칙은 똑같은데 범위만 쪼개져 쌓인 조건부서식을 하나로 합칩니다."),
    "M5": ("빈 도형 지우기", "글자도 색도 테두리도 없는 보이지 않는 도형만 지웁니다. 그림은 건드리지 않습니다."),
}

_CATEGORIES = [
    ("image", "그림", lambda n: n.startswith("xl/media/")),
    ("data", "셀 데이터", lambda n: n.startswith("xl/worksheets/") or n == "xl/sharedStrings.xml"),
    ("links", "외부 파일 흔적", lambda n: n.startswith("xl/externalLinks/")),
    ("calc", "계산 캐시", lambda n: n == "xl/calcChain.xml"),
    ("pivot", "피벗 캐시", lambda n: n.startswith("xl/pivotCache/")),
    ("style", "서식", lambda n: n == "xl/styles.xml"),
    ("other", "기타", lambda n: True),
]

_BYTES_RE = re.compile(r"([\d,]{4,}) -> ([\d,]{4,}) bytes")
_SINGLE_BYTES_RE = re.compile(r"([\d,]{4,}) bytes")
_LOG_DISPLAY_LIMIT = 300_000


def is_valid_xlsx(path: Path) -> bool:
    if path.suffix.lower() != ".xlsx" or path.name.startswith("~$"):
        return False
    try:
        with zipfile.ZipFile(path) as zf:
            return "xl/workbook.xml" in zf.namelist()
    except (zipfile.BadZipFile, OSError):
        return False


def _humanize(text: str) -> str:
    text = _BYTES_RE.sub(
        lambda m: f"{human_size(int(m.group(1).replace(',', '')))} → "
        f"{human_size(int(m.group(2).replace(',', '')))}",
        text,
    )
    return _SINGLE_BYTES_RE.sub(lambda m: human_size(int(m.group(1).replace(",", ""))), text)


def summarize_profile(profile: ProfileResult) -> dict:
    total = sum(p.compressed_size for p in profile.ranked_parts) or 1
    buckets: dict[str, int] = {}
    for part in profile.ranked_parts:
        key = next(k for k, _label, match in _CATEGORIES if match(part.name))
        buckets[key] = buckets.get(key, 0) + part.compressed_size
    composition = [
        {"key": key, "label": label, "bytes": buckets[key], "pct": round(buckets[key] / total * 100, 1)}
        for key, label, _match in _CATEGORIES
        if buckets.get(key)
    ]
    findings = []
    for mid in MODULE_UI:
        module = profile.module(mid)
        if module.default_on:
            findings.append({"id": mid, "title": MODULE_UI[mid][0], "evidence": module.evidence})
    return {"composition": composition, "findings": findings}


def summarize_report(report: ProcessingReport) -> dict:
    changes = []
    for result in report.module_results:
        if not result.changed or not result.log_lines:
            continue
        detail = result.log_lines[0].split(": ", 1)[-1]
        changes.append({"title": MODULE_UI.get(result.module_id, (result.module_id,))[0], "detail": _humanize(detail)})
    problems = list(report.verification.mismatches) if report.verification else []
    culprit = MODULE_UI.get(report.checkpoint_culprit, (None,))[0] if report.checkpoint_culprit else None
    return {
        "ok": report.succeeded,
        "original": report.original_size,
        "cleaned": report.cleaned_size,
        "ratio": report.saved_ratio,
        "output": report.output_path,
        "log": report.log_path,
        "error": report.error,
        "problems": problems,
        "culprit": culprit,
        "changes": changes,
    }


class Api:
    def __init__(self) -> None:
        self._window = None
        self._entries: dict[str, Path] = {}
        self._diag_queue: queue.Queue[str] = queue.Queue()
        self._output_dir: str | None = None
        self._cancel = threading.Event()
        self._busy = False
        threading.Thread(target=self._diagnosis_loop, daemon=True).start()

    # -- 내부 -----------------------------------------------------------------
    def attach(self, window) -> None:
        self._window = window

    def _emit(self, event: str, payload: dict) -> None:
        if self._window is None:
            return
        script = (
            f"window.onBackend && window.onBackend({json.dumps(event)}, "
            f"{json.dumps(payload, ensure_ascii=False)})"
        )
        try:
            self._window.evaluate_js(script)
        except Exception:
            pass  # 창이 닫히는 중이면 무시

    def _diagnosis_loop(self) -> None:
        while True:
            fid = self._diag_queue.get()
            path = self._entries.get(fid)
            if path is None:
                continue
            try:
                self._emit("diagnosed", {"id": fid, **summarize_profile(classify(str(path)))})
            except Exception as exc:
                self._emit("diagnoseFailed", {"id": fid, "error": str(exc)})

    def add_paths(self, paths: list[str]) -> None:
        """파일·폴더 경로를 받아 목록에 넣고 진단을 예약한다. 폴더는 그 안의
        .xlsx만(하위 폴더 제외), 이미 정리된 결과물(_cleaned)과 엑셀 임시파일(~$)은 뺀다."""
        if self._busy:
            self._emit("notice", {"message": "정리하는 동안에는 파일을 추가할 수 없습니다."})
            return
        added, skipped = [], []
        known = {p.resolve() for p in self._entries.values()}
        for raw in paths:
            path = Path(raw)
            if path.is_dir():
                candidates = [
                    p for p in sorted(path.glob("*.xlsx"))
                    if not p.stem.endswith(CLEANED_SUFFIX) and not p.name.startswith("~$")
                ]
            else:
                candidates = [path]
            for candidate in candidates:
                if not is_valid_xlsx(candidate):
                    skipped.append(candidate.name)
                    continue
                resolved = candidate.resolve()
                if resolved in known:
                    continue
                known.add(resolved)
                fid = uuid.uuid4().hex[:8]
                self._entries[fid] = candidate
                added.append({
                    "id": fid,
                    "name": candidate.name,
                    "path": str(candidate),
                    "size": candidate.stat().st_size,
                })
                self._diag_queue.put(fid)
        self._emit("filesAdded", {"added": added, "skipped": skipped})

    # -- JS에서 부르는 메서드 ------------------------------------------------
    def pick_files(self) -> None:
        import webview

        result = self._window.create_file_dialog(
            webview.FileDialog.OPEN, allow_multiple=True, file_types=("Excel 파일 (*.xlsx)",)
        )
        if result:
            self.add_paths(list(result))

    def pick_folder(self) -> None:
        import webview

        result = self._window.create_file_dialog(webview.FileDialog.FOLDER)
        if result:
            self.add_paths([result[0] if isinstance(result, (list, tuple)) else result])

    def choose_output_dir(self) -> str | None:
        import webview

        result = self._window.create_file_dialog(webview.FileDialog.FOLDER)
        if result:
            self._output_dir = result[0] if isinstance(result, (list, tuple)) else result
        return self._output_dir

    def reset_output_dir(self) -> None:
        self._output_dir = None

    def remove_file(self, fid: str) -> None:
        if not self._busy:
            self._entries.pop(fid, None)

    def clear_files(self) -> None:
        if not self._busy:
            self._entries.clear()

    def start(self, file_ids: list[str], modules: list[str]) -> bool:
        if self._busy or not file_ids:
            return False
        self._busy = True
        self._cancel.clear()
        threading.Thread(
            target=self._run, args=(list(file_ids), set(modules)), daemon=True
        ).start()
        return True

    def cancel(self) -> None:
        self._cancel.set()

    def _run(self, file_ids: list[str], modules: set[str]) -> None:
        steps = sum(1 for mid in FIXED_ORDER if mid in modules) + 1
        try:
            for fid in file_ids:
                if self._cancel.is_set():
                    self._emit("cancelled", {})
                    return
                path = self._entries.get(fid)
                if path is None:
                    continue
                self._emit("fileStarted", {"id": fid})
                counter = {"step": 0}

                def progress(stage: str, fid: str = fid, counter: dict = counter) -> None:
                    mid = stage.split(" ", 1)[0]
                    text = MODULE_UI[mid][0] if mid in MODULE_UI else stage
                    counter["step"] = min(counter["step"] + 1, steps)
                    self._emit("fileProgress", {
                        "id": fid, "stage": text, "step": counter["step"], "steps": steps,
                    })

                try:
                    report = process_file(path, modules, self._output_dir, progress=progress)
                    self._emit("fileDone", {"id": fid, **summarize_report(report)})
                except Exception as exc:  # 한 파일의 오류가 나머지를 멈추면 안 된다
                    self._emit("fileDone", {
                        "id": fid, "ok": False, "error": str(exc), "original": path.stat().st_size,
                        "cleaned": None, "ratio": 0, "output": None, "log": None,
                        "problems": [], "culprit": None, "changes": [],
                    })
            self._emit("allDone", {})
        finally:
            self._busy = False

    def open_location(self, path: str) -> None:
        target = Path(path)
        if target.exists():
            subprocess.Popen(["explorer", "/select,", str(target)])
        elif target.parent.exists():
            os.startfile(target.parent)  # noqa: S606 - 사용자가 누른 '폴더 열기'

    def read_log(self, path: str) -> str:
        try:
            text = Path(path).read_text(encoding="utf-8")
        except OSError as exc:
            return f"처리 기록을 읽을 수 없습니다: {exc}"
        if len(text) > _LOG_DISPLAY_LIMIT:
            text = text[:_LOG_DISPLAY_LIMIT] + "\n\n… (너무 길어서 일부만 표시했습니다. 전체는 파일을 직접 열어 보세요.)"
        return text

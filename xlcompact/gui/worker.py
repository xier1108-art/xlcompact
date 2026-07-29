"""파이프라인을 백그라운드 스레드에서 돌리고, queue.Queue로 결과를 Tk
메인루프에 안전하게 전달한다. Tk는 스레드 안전하지 않으므로 워커 스레드가
위젯을 직접 건드리면 안 된다 — 그래서 app.py가 root.after()로 큐를
주기적으로 폴링하는 방식을 쓴다."""
from __future__ import annotations

import queue
import threading
from pathlib import Path

from xlcompact.pipeline.orchestrator import process_file


class PipelineWorker(threading.Thread):
    def __init__(
        self,
        files: list[Path],
        enabled_modules: set[str],
        output_dir: Path | None,
        result_queue: queue.Queue,
    ):
        super().__init__(daemon=True)
        self.files = files
        self.enabled_modules = enabled_modules
        self.output_dir = output_dir
        self.result_queue = result_queue
        self.cancel_event = threading.Event()

    def cancel(self) -> None:
        self.cancel_event.set()

    def run(self) -> None:
        for index, path in enumerate(self.files):
            if self.cancel_event.is_set():
                self.result_queue.put(("cancelled", index))
                return
            self.result_queue.put(("started", (index, path)))
            try:
                report = process_file(path, self.enabled_modules, self.output_dir)
                self.result_queue.put(("file_done", (index, path, report)))
            except Exception as exc:  # 배치 전체가 죽지 않도록 파일 단위로 격리
                self.result_queue.put(("file_error", (index, path, str(exc))))
        self.result_queue.put(("all_done", None))

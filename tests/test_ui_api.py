"""웹 화면 백엔드(Api)의 흐름 테스트. 실제 창 없이, 화면으로 보내는 이벤트를
가로채서 파일 추가 -> 진단 -> 정리 -> 완료가 끝까지 도는지 확인한다."""
import shutil
import threading
import time
from pathlib import Path

import pytest

from xlcompact.diagnosis.profile import classify
from xlcompact.ui.api import Api, summarize_profile

SAMPLES = Path(__file__).parent / "fixtures" / "samples"


def _require_sample(name: str) -> Path:
    p = SAMPLES / name
    if not p.exists():
        pytest.skip(f"sample not generated: {name}")
    return p


class RecordingApi(Api):
    def __init__(self):
        self.events: list[tuple[str, dict]] = []
        self._cond = threading.Condition()
        super().__init__()

    def _emit(self, event, payload):
        with self._cond:
            self.events.append((event, payload))
            self._cond.notify_all()

    def wait_for(self, event, count=1, timeout=30):
        deadline = time.time() + timeout
        with self._cond:
            while sum(1 for e, _ in self.events if e == event) < count:
                remaining = deadline - time.time()
                if remaining <= 0:
                    raise AssertionError(f"timed out waiting for {event}: {self.events}")
                self._cond.wait(remaining)
        return [p for e, p in self.events if e == event]


def test_summarize_profile_is_human_readable():
    summary = summarize_profile(classify(str(_require_sample("image_bloat.xlsx"))))
    assert abs(sum(c["pct"] for c in summary["composition"]) - 100) < 1
    assert summary["composition"][0]["label"] == "그림"
    titles = [f["title"] for f in summary["findings"]]
    assert "그림 줄이기" in titles
    assert all("M" not in f["title"] for f in summary["findings"]), "모듈 번호를 화면에 노출하면 안 된다"


def test_add_folder_skips_cleaned_outputs_and_non_excel(tmp_path):
    shutil.copy(_require_sample("orphan_names.xlsx"), tmp_path / "a.xlsx")
    shutil.copy(_require_sample("orphan_names.xlsx"), tmp_path / "a_cleaned.xlsx")
    (tmp_path / "~$a.xlsx").write_bytes(b"lock")
    (tmp_path / "broken.xlsx").write_bytes(b"not a zip")

    api = RecordingApi()
    api.add_paths([str(tmp_path)])

    added = api.wait_for("filesAdded")[0]
    assert [f["name"] for f in added["added"]] == ["a.xlsx"]
    assert added["skipped"] == ["broken.xlsx"]

    diagnosed = api.wait_for("diagnosed")[0]
    assert diagnosed["id"] == added["added"][0]["id"]

    api.add_paths([str(tmp_path / "a.xlsx")])
    assert api.wait_for("filesAdded", count=2)[1]["added"] == [], "같은 파일을 두 번 넣으면 안 된다"


def test_full_run_emits_progress_and_result(tmp_path):
    work = tmp_path / "combined.xlsx"
    shutil.copy(_require_sample("combined.xlsx"), work)

    api = RecordingApi()
    api.add_paths([str(work)])
    fid = api.wait_for("filesAdded")[0]["added"][0]["id"]
    assert api.start([fid], ["M1", "M2", "M3", "M4", "M8"])
    api.wait_for("allDone")

    progress = api.wait_for("fileProgress")
    assert progress[-1]["step"] == progress[-1]["steps"]
    assert all("M" != p["stage"][:1] for p in progress), "진행 표시에도 모듈 번호 대신 이름을 써야 한다"

    done = api.wait_for("fileDone")[0]
    assert done["ok"], done
    assert done["cleaned"] < done["original"]
    assert Path(done["output"]).exists() and Path(done["log"]).exists()
    assert all("bytes" not in c["detail"] for c in done["changes"]), "크기는 MB/KB로 보여줘야 한다"


def test_cannot_add_files_while_running(tmp_path):
    api = RecordingApi()
    api._busy = True
    api.add_paths([str(_require_sample("orphan_names.xlsx"))])
    assert api.wait_for("notice")
    assert not any(e == "filesAdded" for e, _ in api.events)

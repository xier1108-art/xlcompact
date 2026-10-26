import shutil
from pathlib import Path

import pytest

from xlcompact.pipeline.orchestrator import FIXED_ORDER, process_file

SAMPLES = Path(__file__).parent / "fixtures" / "samples"


def _require_sample(name: str) -> Path:
    p = SAMPLES / name
    if not p.exists():
        pytest.skip(f"sample not generated: {name}")
    return p


def test_all_modules_enabled_reduces_size_and_passes_verification(tmp_path):
    src = _require_sample("combined.xlsx")
    work_copy = tmp_path / "combined.xlsx"
    shutil.copy(src, work_copy)
    original_bytes = work_copy.read_bytes()

    report = process_file(work_copy, enabled_modules=set(FIXED_ORDER), output_dir=tmp_path)

    assert report.succeeded, report.verification.mismatches if report.verification else report.error
    assert report.output_path is not None
    assert Path(report.output_path).exists()
    assert report.cleaned_size < report.original_size

    # 원본 파일은 바이트 하나도 바뀌지 않아야 한다
    assert work_copy.read_bytes() == original_bytes
    assert not list(tmp_path.glob("*.tmp"))

    log_path = tmp_path / "combined_cleaned_log.txt"
    assert log_path.exists()
    assert "검증: 통과" in log_path.read_text(encoding="utf-8")


def test_disabled_module_is_not_applied(tmp_path):
    src = _require_sample("image_bloat.xlsx")
    work_copy = tmp_path / "image_bloat.xlsx"
    shutil.copy(src, work_copy)

    # M1(이미지)만 비활성화하면 이미지 크기가 줄어들지 않아야 한다
    report = process_file(work_copy, enabled_modules={"M3"}, output_dir=tmp_path)

    assert report.succeeded
    m1_results = [r for r in report.module_results if r.module_id == "M1"]
    assert m1_results == []  # M1은 아예 실행되지 않음


def test_no_modules_enabled_is_a_clean_noop(tmp_path):
    src = _require_sample("combined.xlsx")
    work_copy = tmp_path / "combined.xlsx"
    shutil.copy(src, work_copy)

    report = process_file(work_copy, enabled_modules=set(), output_dir=tmp_path)

    assert report.succeeded
    assert report.module_results == []


def test_output_placed_in_custom_output_dir(tmp_path):
    src = _require_sample("orphan_names.xlsx")
    work_copy = tmp_path / "orphan_names.xlsx"
    shutil.copy(src, work_copy)

    out_dir = tmp_path / "out"
    report = process_file(work_copy, enabled_modules={"M3"}, output_dir=out_dir)

    assert report.succeeded
    assert Path(report.output_path).parent == out_dir

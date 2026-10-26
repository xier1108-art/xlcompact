"""오케스트레이터가 실제로 '검증 실패 시 결과 파일을 만들지 않고 원본을
그대로 둔다'는 핵심 약속을 지키는지, 고의로 손상시키는 테스트 더블로 확인한다."""
import shutil
from pathlib import Path

import pytest

import xlcompact.pipeline.orchestrator as orch
from xlcompact.constants import qn
from xlcompact.modules.base import CleanupModule, ModuleResult

SAMPLES = Path(__file__).parent / "fixtures" / "samples"


def _require_sample(name: str) -> Path:
    p = SAMPLES / name
    if not p.exists():
        pytest.skip(f"sample not generated: {name}")
    return p


class _CorruptingModule(CleanupModule):
    """테스트 전용: M3 자리에 끼워 넣어 셀 값을 고의로 망가뜨린다."""

    module_id = "M3"
    label = "corrupting-test-double"

    def run(self, package):
        sheet_root = package.get_xml("xl/worksheets/sheet1.xml")
        for c in sheet_root.iter(qn("main:c")):
            if c.find(qn("main:f")) is not None:
                continue  # 수식 셀의 캐시값은 검증 대상이 아니므로 건드려도 안 잡힘
            v = c.find(qn("main:v"))
            if v is not None:
                v.text = "999999999"
                break
        package.put_xml("xl/worksheets/sheet1.xml", sheet_root)
        return ModuleResult(
            self.module_id, changed=True, stats={}, log_lines=["intentional corruption for test"]
        )


def test_rollback_on_deliberate_corruption(tmp_path, monkeypatch):
    src = _require_sample("orphan_names.xlsx")
    work_copy = tmp_path / "case.xlsx"
    shutil.copy(src, work_copy)
    original_bytes = work_copy.read_bytes()

    monkeypatch.setattr(
        orch, "_MODULE_CLASSES", {**orch._MODULE_CLASSES, "M3": _CorruptingModule}
    )

    report = orch.process_file(work_copy, enabled_modules={"M3"}, output_dir=tmp_path)

    assert not report.succeeded
    assert report.output_path is None
    assert report.cleaned_size is None
    assert not (tmp_path / "case_cleaned.xlsx").exists()
    assert not list(tmp_path.glob("*.tmp")), "검증 실패 시 임시 파일도 남기면 안 된다"
    assert work_copy.read_bytes() == original_bytes, "원본 파일이 조금이라도 바뀌면 안 된다"
    assert report.checkpoint_culprit == "M3"

    log_text = (tmp_path / "case_cleaned_log.txt").read_text(encoding="utf-8")
    assert "검증: 실패" in log_text
    assert "M3" in log_text


class _StructurallyBreakingModule(CleanupModule):
    """테스트 전용: 셀 값/수식은 안 건드리지만(우리 해시 검증은 통과) 외부링크
    파트를 스키마상 파싱 불가능한 상태(예전 M7 버그 재현: sheetDataSet을
    완전히 0개로 비움)로 만든다. openpyxl 이중 확인 안전망이 이런 것도
    잡아내야 한다."""

    module_id = "M7"
    label = "structurally-breaking-test-double"

    def run(self, package):
        root = package.get_xml("xl/externalLinks/externalLink1.xml")
        for sheet_data_set in root.iter(qn("main:sheetDataSet")):
            for child in list(sheet_data_set):
                sheet_data_set.remove(child)
        package.put_xml("xl/externalLinks/externalLink1.xml", root)
        return ModuleResult(
            self.module_id, changed=True, stats={}, log_lines=["intentional structural break"]
        )


def test_rollback_on_structural_corruption_not_caught_by_value_hash(tmp_path, monkeypatch):
    """값/수식 해시는 통과하지만 openpyxl로 못 여는 손상이면(실제로 겪었던
    사고 패턴) 그래도 결과 파일을 만들면 안 된다."""
    src = _require_sample("external_links.xlsx")
    work_copy = tmp_path / "case2.xlsx"
    shutil.copy(src, work_copy)
    original_bytes = work_copy.read_bytes()

    monkeypatch.setattr(
        orch, "_MODULE_CLASSES", {**orch._MODULE_CLASSES, "M7": _StructurallyBreakingModule}
    )

    report = orch.process_file(work_copy, enabled_modules={"M7"}, output_dir=tmp_path)

    assert not report.succeeded
    assert report.output_path is None
    assert not (tmp_path / "case2_cleaned.xlsx").exists()
    assert work_copy.read_bytes() == original_bytes
    assert report.verification is not None
    assert any("openpyxl" in m for m in report.verification.mismatches)

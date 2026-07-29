import time
from pathlib import Path

import openpyxl
import pytest

from xlcompact.constants import NS, qn
from xlcompact.modules.m3_orphan_names import OrphanNamesModule
from xlcompact.verify.verifier import verify_package
from xlcompact.xmlio.package import OpcPackage

SAMPLES = Path(__file__).parent / "fixtures" / "samples"


def _require_sample(name: str) -> Path:
    p = SAMPLES / name
    if not p.exists():
        pytest.skip(f"sample not generated: {name}")
    return p


def test_removes_ref_error_and_unused_names_keeps_referenced_one():
    path = _require_sample("orphan_names.xlsx")
    before = OpcPackage(path)
    after = OpcPackage(path)

    result = OrphanNamesModule().run(after)

    assert result.changed
    # BadRef1..5 (#REF! 오류) + UnusedGood (미사용) = 6개
    assert result.stats["names_removed"] == 6
    assert result.stats["names_removed_ref_error"] == 5
    assert result.stats["names_removed_unused"] == 1

    wb_root = after.get_xml("xl/workbook.xml")
    names = [dn.get("name") for dn in wb_root.iter(qn("main:definedName"))]
    assert "GoodRange" in names  # =SUM(GoodRange) 수식이 참조하므로 보호됨
    assert "UnusedGood" not in names
    assert all(not n.startswith("BadRef") for n in names)

    verification = verify_package(before, after)
    assert verification.passed, verification.mismatches


def test_noop_on_file_without_orphan_names(simple_xlsx):
    before = OpcPackage(simple_xlsx)
    after = OpcPackage(simple_xlsx)
    result = OrphanNamesModule().run(after)
    assert not result.changed

    verification = verify_package(before, after)
    assert verification.passed


def test_thousands_of_orphan_names_stay_fast(tmp_path):
    """실사용자 파일(공사 견적서)에서 이름정의 9600여 개짜리 워크북 처리가
    타임아웃 없이 끝나야 한다는 걸 확인하는 회귀 테스트. 예전 구현은
    이름마다 전체 수식을 다시 스캔해서(O(이름수 x 수식수)) 90초가 넘어도
    끝나지 않았다."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    for row in range(1, 201):
        ws.cell(row=row, column=1, value=row)
        ws.cell(row=row, column=2, value=f"=A{row}+1")
    path = tmp_path / "many_names.xlsx"
    wb.save(path)

    pkg = OpcPackage(path)
    wb_root = pkg.get_xml("xl/workbook.xml")
    defined_names_el = wb_root.find(qn("main:definedNames"))
    if defined_names_el is None:
        defined_names_el = wb_root.makeelement(f"{{{NS['main']}}}definedNames", {})
        wb_root.append(defined_names_el)
    for i in range(3000):
        dn = defined_names_el.makeelement(
            f"{{{NS['main']}}}definedName", {"name": f"Orphan{i}"}
        )
        dn.text = "#REF!"
        defined_names_el.append(dn)
    pkg.put_xml("xl/workbook.xml", wb_root)
    prepared_path = tmp_path / "many_names_prepared.xlsx"
    pkg.save(prepared_path)

    before = OpcPackage(prepared_path)
    after = OpcPackage(prepared_path)

    started = time.time()
    result = OrphanNamesModule().run(after)
    elapsed = time.time() - started

    assert result.stats["names_removed"] == 3000
    assert elapsed < 5.0, f"too slow: {elapsed:.2f}s (O(n^2) regression?)"

    verification = verify_package(before, after)
    assert verification.passed, verification.mismatches

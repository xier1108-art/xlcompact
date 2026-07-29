import tempfile
from pathlib import Path

import openpyxl
import pytest
from openpyxl.styles import PatternFill
from openpyxl.workbook.defined_name import DefinedName

from xlcompact.constants import qn
from xlcompact.modules.m2_used_range import UsedRangeTrimModule
from xlcompact.verify.verifier import verify_package
from xlcompact.xmlio.package import OpcPackage

SAMPLES = Path(__file__).parent / "fixtures" / "samples"


def _require_sample(name: str) -> Path:
    p = SAMPLES / name
    if not p.exists():
        pytest.skip(f"sample not generated: {name}")
    return p


def _save_tmp(wb) -> Path:
    tmp = Path(tempfile.mkdtemp()) / "m2_case.xlsx"
    wb.save(tmp)
    return tmp


def _apply_style_bloat(ws, max_row: int, max_col: int) -> None:
    fill = PatternFill(start_color="FFDDDDDD", end_color="FFDDDDDD", fill_type="solid")
    for row in range(1, max_row + 1):
        for col in range(1, max_col + 1):
            c = ws.cell(row=row, column=col)
            if c.value is None:
                c.fill = fill


def test_trims_used_range_bloat_and_preserves_data():
    path = _require_sample("used_range_bloat.xlsx")
    before = OpcPackage(path)
    after = OpcPackage(path)

    result = UsedRangeTrimModule().run(after)

    assert result.changed
    assert result.stats["rows_removed"] > 0 or result.stats["style_only_cells_removed"] > 0

    dim = after.get_xml("xl/worksheets/sheet1.xml").find(qn("main:dimension"))
    # fixture data lives in A1:B10, styled range extends to T500 (col 20, row 500)
    assert dim.get("ref") in ("A1:B10", "A1:B11")

    verification = verify_package(before, after)
    assert verification.passed, verification.mismatches


def test_merged_cell_beyond_data_is_protected():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws["A1"] = "data"
    ws.merge_cells("A1:E20")  # far beyond the single data cell
    _apply_style_bloat(ws, max_row=100, max_col=30)  # extra bloat beyond the merge too
    path = _save_tmp(wb)

    before = OpcPackage(path)
    after = OpcPackage(path)
    result = UsedRangeTrimModule().run(after)
    assert result.changed

    dim = after.get_xml("xl/worksheets/sheet1.xml").find(qn("main:dimension"))
    assert dim.get("ref") == "A1:E20"

    # row 20 (bottom of the merge) must survive with all 5 columns intact
    sheet_root = after.get_xml("xl/worksheets/sheet1.xml")
    row20 = next(r for r in sheet_root.iter(qn("main:row")) if r.get("r") == "20")
    assert len(row20.findall(qn("main:c"))) == 5

    verification = verify_package(before, after)
    assert verification.passed, verification.mismatches


def test_defined_name_beyond_data_is_protected():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Data"
    ws["A1"] = "x"
    wb.defined_names["Anchor"] = DefinedName("Anchor", attr_text="Data!$A$1:$J$50")
    _apply_style_bloat(ws, max_row=100, max_col=30)
    path = _save_tmp(wb)

    before = OpcPackage(path)
    after = OpcPackage(path)
    result = UsedRangeTrimModule().run(after)
    assert result.changed

    dim = after.get_xml("xl/worksheets/sheet1.xml").find(qn("main:dimension"))
    assert dim.get("ref") == "A1:J50"
    verification = verify_package(before, after)
    assert verification.passed, verification.mismatches


def test_conditional_formatting_beyond_data_is_protected():
    from openpyxl.formatting.rule import CellIsRule

    wb = openpyxl.Workbook()
    ws = wb.active
    ws["A1"] = 1
    fill = PatternFill(start_color="FFFF0000", end_color="FFFF0000", fill_type="solid")
    ws.conditional_formatting.add("A1:D30", CellIsRule(operator="greaterThan", formula=["0"], fill=fill))
    _apply_style_bloat(ws, max_row=100, max_col=30)
    path = _save_tmp(wb)

    before = OpcPackage(path)
    after = OpcPackage(path)
    result = UsedRangeTrimModule().run(after)
    assert result.changed

    dim = after.get_xml("xl/worksheets/sheet1.xml").find(qn("main:dimension"))
    assert dim.get("ref") == "A1:D30"
    verification = verify_package(before, after)
    assert verification.passed, verification.mismatches


def test_garbage_defined_name_reference_does_not_corrupt_dimension():
    """실사용자 파일에서 발견된 회귀 케이스: 죽은 이름정의의 수식 텍스트가
    'Sheet1!QHTJS2EKS' 처럼 우연히 셀 참조 패턴과 비슷하게 생긴 깨진 문자열이면,
    이걸 진짜 범위로 오인해서 dimension을 col=7,922,999 같은 값으로 손상시키면
    안 된다. 그런 토큰은 그냥 무시해야 한다."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    ws["A1"] = "x"
    wb.defined_names["Garbage"] = DefinedName("Garbage", attr_text="Sheet1!QHTJS2EKS")
    _apply_style_bloat(ws, max_row=50, max_col=20)
    path = _save_tmp(wb)

    before = OpcPackage(path)
    after = OpcPackage(path)
    result = UsedRangeTrimModule().run(after)
    assert result.changed

    dim = after.get_xml("xl/worksheets/sheet1.xml").find(qn("main:dimension"))
    ref = dim.get("ref")
    assert ref == "A1:A1", ref
    # 열 문자가 유효한 엑셀 범위(XFD=16384열) 안에 있어야 한다
    end_col_letters = "".join(ch for ch in ref.split(":")[-1] if ch.isalpha())
    assert len(end_col_letters) <= 3

    verification = verify_package(before, after)
    assert verification.passed, verification.mismatches


def test_never_removes_a_cell_with_data():
    path = _require_sample("used_range_bloat.xlsx")
    before = OpcPackage(path)
    after = OpcPackage(path)
    UsedRangeTrimModule().run(after)

    verification = verify_package(before, after)
    assert verification.passed, verification.mismatches


def test_noop_on_file_without_bloat(simple_xlsx):
    before = OpcPackage(simple_xlsx)
    after = OpcPackage(simple_xlsx)
    result = UsedRangeTrimModule().run(after)
    assert not result.changed
    assert verify_package(before, after).passed

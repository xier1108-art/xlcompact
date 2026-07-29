from pathlib import Path

import pytest

from xlcompact.constants import qn
from xlcompact.modules.m4_conditional_format import ConditionalFormatMergeModule
from xlcompact.verify.verifier import verify_package
from xlcompact.xmlio.package import OpcPackage

SAMPLES = Path(__file__).parent / "fixtures" / "samples"


def _require_sample(name: str) -> Path:
    p = SAMPLES / name
    if not p.exists():
        pytest.skip(f"sample not generated: {name}")
    return p


def test_merges_fragmented_identical_rules():
    path = _require_sample("cf_fragmented.xlsx")
    before = OpcPackage(path)
    after = OpcPackage(path)

    sheet_part = "xl/worksheets/sheet1.xml"
    blocks_before = len(after.get_xml(sheet_part).findall(qn("main:conditionalFormatting")))
    assert blocks_before == 4  # fixture creates 4 fragmented blocks, same rule

    result = ConditionalFormatMergeModule().run(after)

    assert result.changed
    assert result.stats["groups_merged"] == 1
    assert result.stats["blocks_removed"] == 3

    root_after = after.get_xml(sheet_part)
    blocks_after = root_after.findall(qn("main:conditionalFormatting"))
    assert len(blocks_after) == 1
    sqref_tokens = set(blocks_after[0].get("sqref").split())
    assert sqref_tokens == {"A2:A10", "B2:B10", "A20:A30", "B20:B30"}

    # priority renumbered starting at 1, sequential, unique
    priorities = [r.get("priority") for r in root_after.iter(qn("main:cfRule"))]
    assert priorities == [str(i) for i in range(1, len(priorities) + 1)]

    verification = verify_package(before, after)
    assert verification.passed, verification.mismatches


def test_noop_on_file_without_conditional_formatting(simple_xlsx):
    before = OpcPackage(simple_xlsx)
    after = OpcPackage(simple_xlsx)
    result = ConditionalFormatMergeModule().run(after)
    assert not result.changed
    assert verify_package(before, after).passed


def test_does_not_merge_different_rules():
    """규칙이 다르면(연산자·수식이 다름) 절대 병합하면 안 된다."""
    import openpyxl
    from openpyxl.formatting.rule import CellIsRule
    from openpyxl.styles import PatternFill

    wb = openpyxl.Workbook()
    ws = wb.active
    fill = PatternFill(start_color="FFFF0000", end_color="FFFF0000", fill_type="solid")
    ws.conditional_formatting.add("A1:A10", CellIsRule(operator="greaterThan", formula=["5"], fill=fill))
    ws.conditional_formatting.add("B1:B10", CellIsRule(operator="lessThan", formula=["5"], fill=fill))

    import tempfile
    from pathlib import Path as P

    tmp = P(tempfile.mkdtemp()) / "diff_rules.xlsx"
    wb.save(tmp)

    before = OpcPackage(tmp)
    after = OpcPackage(tmp)
    result = ConditionalFormatMergeModule().run(after)
    assert not result.changed
    assert verify_package(before, after).passed

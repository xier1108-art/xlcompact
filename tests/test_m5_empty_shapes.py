from pathlib import Path

import pytest

from xlcompact.constants import qn
from xlcompact.modules.m5_empty_shapes import EmptyShapeRemovalModule
from xlcompact.verify.verifier import verify_package
from xlcompact.xmlio.package import OpcPackage

SAMPLES = Path(__file__).parent / "fixtures" / "samples"


def _require_sample(name: str) -> Path:
    p = SAMPLES / name
    if not p.exists():
        pytest.skip(f"sample not generated: {name}")
    return p


def test_removes_empty_shape_and_drops_drawing_part():
    path = _require_sample("empty_shapes.xlsx")
    before = OpcPackage(path)
    after = OpcPackage(path)

    assert after.has_part("xl/drawings/drawing1.xml")

    result = EmptyShapeRemovalModule().run(after)

    assert result.changed
    assert result.stats["shapes_removed"] == 1
    assert result.stats["drawing_parts_fully_removed"] == 1
    assert not after.has_part("xl/drawings/drawing1.xml")

    sheet_root = after.get_xml("xl/worksheets/sheet1.xml")
    assert sheet_root.find(qn("main:drawing")) is None

    verification = verify_package(before, after)
    assert verification.passed, verification.mismatches


def test_does_not_touch_real_pictures():
    path = _require_sample("image_bloat.xlsx")
    before = OpcPackage(path)
    after = OpcPackage(path)

    result = EmptyShapeRemovalModule().run(after)
    assert not result.changed

    verification = verify_package(before, after)
    assert verification.passed, verification.mismatches


def test_noop_on_file_without_drawings(simple_xlsx):
    before = OpcPackage(simple_xlsx)
    after = OpcPackage(simple_xlsx)
    result = EmptyShapeRemovalModule().run(after)
    assert not result.changed
    assert verify_package(before, after).passed

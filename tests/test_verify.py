from xlcompact.constants import NS
from xlcompact.verify.verifier import verify_package
from xlcompact.xmlio.package import OpcPackage


def test_identical_package_passes(simple_xlsx):
    before = OpcPackage(simple_xlsx)
    after = OpcPackage(simple_xlsx)
    result = verify_package(before, after)
    assert result.passed
    assert result.mismatches == []


def test_changed_cell_value_fails(simple_xlsx):
    before = OpcPackage(simple_xlsx)
    after = OpcPackage(simple_xlsx)

    sheet_root = after.get_xml("xl/worksheets/sheet1.xml")
    changed = False
    for c in sheet_root.iter(f"{{{NS['main']}}}c"):
        if c.get("r") == "B2":
            v = c.find(f"{{{NS['main']}}}v")
            if v is not None:
                v.text = "999999"
                changed = True
    assert changed, "test fixture must contain cell B2 with a value"
    after.put_xml("xl/worksheets/sheet1.xml", sheet_root)

    result = verify_package(before, after)
    assert not result.passed
    assert any("Sheet1" in m for m in result.mismatches)


def test_style_only_change_does_not_fail(simple_xlsx):
    """서식만 바뀌고 값/수식이 그대로면 검증은 통과해야 한다 (M2/M4/M5가
    정상적으로 서식을 바꿀 때 오탐을 내지 않는지 확인)."""
    before = OpcPackage(simple_xlsx)
    after = OpcPackage(simple_xlsx)

    sheet_root = after.get_xml("xl/worksheets/sheet1.xml")
    for c in sheet_root.iter(f"{{{NS['main']}}}c"):
        c.set("s", "5")  # 실제 styles.xml에 해당 인덱스가 없어도 검증 로직 자체엔 무관
    after.put_xml("xl/worksheets/sheet1.xml", sheet_root)

    result = verify_package(before, after)
    assert result.passed, result.mismatches


def test_removed_cell_value_fails(simple_xlsx):
    before = OpcPackage(simple_xlsx)
    after = OpcPackage(simple_xlsx)

    sheet_root = after.get_xml("xl/worksheets/sheet1.xml")
    for c in list(sheet_root.iter(f"{{{NS['main']}}}c")):
        if c.get("r") == "B3":  # formula cell in fixture
            c.getparent().remove(c)
    after.put_xml("xl/worksheets/sheet1.xml", sheet_root)

    result = verify_package(before, after)
    assert not result.passed

from xlcompact.xmlio.package import OpcPackage
from tests.conftest import read_all_parts


def test_roundtrip_without_modification_is_byte_identical(simple_xlsx, tmp_path):
    original_parts = read_all_parts(simple_xlsx)

    pkg = OpcPackage(simple_xlsx)
    out_path = tmp_path / "roundtrip.xlsx"
    pkg.save(out_path)

    new_parts = read_all_parts(out_path)
    assert set(new_parts.keys()) == set(original_parts.keys())
    for name in original_parts:
        assert new_parts[name] == original_parts[name], f"part changed: {name}"


def test_put_xml_only_changes_targeted_part(simple_xlsx, tmp_path):
    original_parts = read_all_parts(simple_xlsx)

    pkg = OpcPackage(simple_xlsx)
    root = pkg.get_xml("xl/workbook.xml")
    pkg.put_xml("xl/workbook.xml", root)  # no-op mutation, just round through parse+serialize

    out_path = tmp_path / "touched.xlsx"
    pkg.save(out_path)
    new_parts = read_all_parts(out_path)

    for name in original_parts:
        if name == "xl/workbook.xml":
            continue
        assert new_parts[name] == original_parts[name], f"untouched part changed: {name}"


def test_remove_part(simple_xlsx, tmp_path):
    pkg = OpcPackage(simple_xlsx)
    assert pkg.has_part("xl/theme/theme1.xml")
    pkg.remove_part("xl/theme/theme1.xml")
    assert not pkg.has_part("xl/theme/theme1.xml")

    out_path = tmp_path / "removed.xlsx"
    pkg.save(out_path)
    new_parts = read_all_parts(out_path)
    assert "xl/theme/theme1.xml" not in new_parts

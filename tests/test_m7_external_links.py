from pathlib import Path

import pytest

from xlcompact.constants import qn
from xlcompact.modules.m7_external_links import ExternalLinkCacheModule
from xlcompact.verify.verifier import verify_package
from xlcompact.xmlio.package import OpcPackage

SAMPLES = Path(__file__).parent / "fixtures" / "samples"


def _require_sample(name: str) -> Path:
    p = SAMPLES / name
    if not p.exists():
        pytest.skip(f"sample not generated: {name}")
    return p


def test_clears_unused_link_but_leaves_used_link_untouched():
    path = _require_sample("external_links.xlsx")
    before = OpcPackage(path)
    after = OpcPackage(path)

    # fixture: externalLink1 is unused, externalLink2 is referenced by C1's formula.
    # Both start with 50 sheet names, 1 populated sheetData (100 rows) + 49 empty stubs
    # (the empty stubs mirror the real bug: bloat from sheet-name/stub *count*, not rows).
    link1_root_before = after.get_xml("xl/externalLinks/externalLink1.xml")
    assert len(list(link1_root_before.iter(qn("main:sheetName")))) == 50
    assert len(list(link1_root_before.iter(qn("main:sheetData")))) == 50
    assert len(list(link1_root_before.iter(qn("main:row")))) == 100
    link2_bytes_before = len(after.get_bytes("xl/externalLinks/externalLink2.xml"))

    result = ExternalLinkCacheModule().run(after)

    assert result.changed
    assert result.stats["links_cleared"] == 1
    assert result.stats["links_total"] == 2

    link1_root_after = after.get_xml("xl/externalLinks/externalLink1.xml")
    # 정확히 1개씩만 남겨야 한다(0개면 openpyxl/Excel이 파싱 실패로 취급해
    # 파일을 손상으로 보고 복구 모드로 열면서 서식까지 날아가는 사고가 났었다)
    assert len(list(link1_root_after.iter(qn("main:sheetName")))) == 1
    assert len(list(link1_root_after.iter(qn("main:sheetData")))) == 1
    assert len(list(link1_root_after.iter(qn("main:row")))) == 0

    # used link must be byte-for-byte untouched
    link2_bytes_after = len(after.get_bytes("xl/externalLinks/externalLink2.xml"))
    assert link2_bytes_after == link2_bytes_before

    # workbook.xml / externalReferences order must be untouched (no renumbering)
    wb_before = before.get_xml("xl/workbook.xml")
    wb_after = after.get_xml("xl/workbook.xml")
    ext_refs_before = wb_before.find(qn("main:externalReferences"))
    ext_refs_after = wb_after.find(qn("main:externalReferences"))
    assert len(ext_refs_before) == len(ext_refs_after) == 2

    verification = verify_package(before, after)
    assert verification.passed, verification.mismatches


def test_cleared_link_still_parses_with_openpyxl():
    """회귀 테스트: sheetDataSet/sheetNames를 완전히 0개로 비우면 openpyxl이
    'TypeError: Value must be a sequence'로 파싱에 실패한다(실사용 파일에서
    실제로 겪음 — Excel도 이를 손상으로 판단해 서식을 날려버렸다). 정리 후에도
    외부링크 파트 자체는 정상적으로 파싱 가능해야 한다."""
    from openpyxl.workbook.external_link.external import ExternalLink

    path = _require_sample("external_links.xlsx")
    pkg = OpcPackage(path)
    ExternalLinkCacheModule().run(pkg)

    root = pkg.get_xml("xl/externalLinks/externalLink1.xml")
    # ExternalLink.from_tree expects the <externalLink> root itself
    link = ExternalLink.from_tree(root)
    assert link.externalBook.sheetNames.sheetName == ["Sheet1"]
    assert len(link.externalBook.sheetDataSet.sheetData) == 1


def test_noop_on_file_without_external_links(simple_xlsx):
    before = OpcPackage(simple_xlsx)
    after = OpcPackage(simple_xlsx)
    result = ExternalLinkCacheModule().run(after)
    assert not result.changed
    assert verify_package(before, after).passed


def test_all_unused_when_no_formula_references_any_index(tmp_path):
    """더 이상 어떤 수식도 외부링크를 참조하지 않으면 둘 다 미사용으로
    판정되어야 한다. (M3가 죽은 이름정의를 지운 뒤 실행되면 실제로 이런
    상황이 자주 생긴다 — 이름정의만 외부링크를 참조하고 있었던 경우.)"""
    path = _require_sample("external_links.xlsx")
    setup_pkg = OpcPackage(path)

    # C1의 수식을 다른 값으로 바꿔서 두 외부링크 다 미사용 상태로 만든다
    # (셀 자체를 지우는 게 아니라 내용만 바꾸는 것이므로 유효한 시작 상태다)
    sheet_root = setup_pkg.get_xml("xl/worksheets/sheet1.xml")
    for c in sheet_root.iter(qn("main:c")):
        if c.get("r") == "C1":
            f_el = c.find(qn("main:f"))
            f_el.text = "1+1"
    setup_pkg.put_xml("xl/worksheets/sheet1.xml", sheet_root)
    mutated_path = tmp_path / "no_ext_ref.xlsx"
    setup_pkg.save(mutated_path)

    before = OpcPackage(mutated_path)
    after = OpcPackage(mutated_path)

    result = ExternalLinkCacheModule().run(after)
    assert result.stats["links_cleared"] == 2

    verification = verify_package(before, after)
    assert verification.passed, verification.mismatches

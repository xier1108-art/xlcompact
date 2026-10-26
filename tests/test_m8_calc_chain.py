import openpyxl

from xlcompact.constants import NS
from xlcompact.modules.m8_calc_chain import CALC_CHAIN_PART, CalcChainModule
from xlcompact.verify.verifier import verify_package
from xlcompact.xmlio.package import OpcPackage
from xlcompact.xmlio.xml_utils import parse_xml


def _with_calc_chain(simple_xlsx, tmp_path):
    """openpyxl은 calcChain을 쓰지 않으므로 엑셀이 만든 것처럼 직접 넣는다."""
    pkg = OpcPackage(simple_xlsx)
    pkg.put_xml(
        CALC_CHAIN_PART,
        parse_xml(f'<calcChain xmlns="{NS["main"]}"><c r="B3" i="1"/></calcChain>'.encode()),
    )
    rels = pkg.get_xml("xl/_rels/workbook.xml.rels")
    rels.append(rels.makeelement(f"{{{NS['pkgrel']}}}Relationship", {
        "Id": "rIdCalc",
        "Type": "http://schemas.openxmlformats.org/officeDocument/2006/relationships/calcChain",
        "Target": "calcChain.xml",
    }))
    pkg.mark_dirty("xl/_rels/workbook.xml.rels")
    ct = pkg.get_xml("[Content_Types].xml")
    ct.append(ct.makeelement(f"{{{NS['ct']}}}Override", {
        "PartName": "/xl/calcChain.xml",
        "ContentType": "application/vnd.openxmlformats-officedocument.spreadsheetml.calcChain+xml",
    }))
    pkg.mark_dirty("[Content_Types].xml")
    path = tmp_path / "with_calc_chain.xlsx"
    pkg.save(path)
    return path


def test_removes_calc_chain_with_its_relationship_and_content_type(simple_xlsx, tmp_path):
    path = _with_calc_chain(simple_xlsx, tmp_path)
    before = OpcPackage(path)
    after = OpcPackage(path)

    result = CalcChainModule().run(after)

    assert result.changed
    assert not after.has_part(CALC_CHAIN_PART)
    rels = after.get_xml("xl/_rels/workbook.xml.rels")
    assert all(
        r.get("Target") != "calcChain.xml"
        for r in rels.findall(f"{{{NS['pkgrel']}}}Relationship")
    )
    ct = after.get_xml("[Content_Types].xml")
    assert all(
        o.get("PartName") != "/xl/calcChain.xml" for o in ct.findall(f"{{{NS['ct']}}}Override")
    )

    assert verify_package(before, after).passed
    out = tmp_path / "out.xlsx"
    after.save(out)
    openpyxl.load_workbook(out)


def test_noop_without_calc_chain(simple_xlsx):
    pkg = OpcPackage(simple_xlsx)
    assert not CalcChainModule().run(pkg).changed

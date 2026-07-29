"""개발/테스트용 비대 xlsx 샘플 생성 스크립트.

주의: 여기서만 openpyxl의 쓰기 기능을 사용한다. 이 스크립트는 xlcompact 도구가
실제로 처리하는 파일을 만드는 게 아니라, xlcompact를 테스트하기 위한 '입력'을
합성하는 용도이므로 openpyxl 저장 방식(차트/피벗 소실 위험)이 문제되지 않는다.

실행: python -m tests.fixtures.make_bloated_samples
결과: tests/fixtures/samples/*.xlsx
"""
from __future__ import annotations

import io
from pathlib import Path

import openpyxl
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import PatternFill
from openpyxl.workbook.defined_name import DefinedName
from PIL import Image

from xlcompact.constants import NS
from xlcompact.xmlio.package import OpcPackage
from xlcompact.xmlio.xml_utils import parse_xml

SAMPLES_DIR = Path(__file__).parent / "samples"


def _basic_workbook() -> openpyxl.Workbook:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Data"
    ws["A1"] = "이름"
    ws["B1"] = "값"
    for i in range(2, 11):
        ws[f"A{i}"] = f"항목{i}"
        ws[f"B{i}"] = i * 10
    return wb


# 1. 사용범위 과잉 -----------------------------------------------------------
def build_used_range_bloat(path: Path) -> None:
    wb = _basic_workbook()
    ws = wb.active
    fill = PatternFill(start_color="FFDDDDDD", end_color="FFDDDDDD", fill_type="solid")
    for row in range(1, 501):
        for col in range(1, 21):
            c = ws.cell(row=row, column=col)
            if c.value is None:
                c.fill = fill
    wb.save(path)


# 2. 사진 첨부형 --------------------------------------------------------------
def build_image_bloat(path: Path, tmp_dir: Path) -> None:
    wb = _basic_workbook()
    ws = wb.active

    img_path = tmp_dir / "big_photo.jpg"
    img = Image.new("RGB", (3000, 2000))
    pixels = img.load()
    for y in range(0, 2000, 7):
        for x in range(0, 3000, 5):
            pixels[x, y] = ((x * 7) % 256, (y * 3) % 256, (x + y) % 256)
    img.save(img_path, format="JPEG", quality=95)

    from openpyxl.drawing.image import Image as XLImage

    xl_img = XLImage(str(img_path))
    xl_img.anchor = "D2"
    ws.add_image(xl_img)
    wb.save(path)


# 3. 안 쓰이는 이름정의 --------------------------------------------------------
def build_orphan_names(path: Path) -> None:
    wb = _basic_workbook()
    ws = wb.active
    for i in range(1, 6):
        wb.defined_names[f"BadRef{i}"] = DefinedName(f"BadRef{i}", attr_text="#REF!")
    wb.defined_names["GoodRange"] = DefinedName("GoodRange", attr_text="Data!$A$1:$B$10")
    # GoodRange는 실제 수식이 참조하므로 보호되어야 하고, UnusedGood은 #REF!는
    # 아니지만 아무 수식도 참조하지 않으므로 새로 넓어진 규칙에 따라 삭제 대상이다.
    wb.defined_names["UnusedGood"] = DefinedName("UnusedGood", attr_text="Data!$C$1:$D$5")
    ws["C1"] = "=SUM(GoodRange)"
    wb.save(path)


# 4. 조건부서식 파편화 --------------------------------------------------------
def build_conditional_format_fragmented(path: Path) -> None:
    wb = _basic_workbook()
    ws = wb.active
    fill = PatternFill(start_color="FFFF0000", end_color="FFFF0000", fill_type="solid")
    for rng in ["A2:A10", "B2:B10", "A20:A30", "B20:B30"]:
        rule = CellIsRule(operator="greaterThan", formula=["5"], fill=fill)
        ws.conditional_formatting.add(rng, rule)
    wb.save(path)


# 5. 피벗캐시 ------------------------------------------------------------------
_PIVOT_CACHE_DEF_TMPL = """<pivotCacheDefinition xmlns="{main}" xmlns:r="{r}" r:id="rId1"
  refreshOnLoad="0" recordCount="{count}">
  <cacheSource type="worksheet"><worksheetSource ref="A1:B11" sheet="Data"/></cacheSource>
  <cacheFields count="2">
    <cacheField name="이름" numFmtId="0"><sharedItems/></cacheField>
    <cacheField name="값" numFmtId="0"><sharedItems containsNumber="1"/></cacheField>
  </cacheFields>
</pivotCacheDefinition>"""

_PIVOT_CACHE_RECORDS_TMPL = """<pivotCacheRecords xmlns="{main}" count="{count}">{records}</pivotCacheRecords>"""

_PIVOT_RELS_TMPL = """<Relationships xmlns="{pkgrel}">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheRecords" Target="pivotCacheRecords1.xml"/>
</Relationships>"""


def build_pivot_cache(path: Path, tmp_dir: Path) -> None:
    wb = _basic_workbook()
    plain_path = tmp_dir / "_plain_for_pivot.xlsx"
    wb.save(plain_path)

    pkg = OpcPackage(plain_path)

    record_count = 200
    records = "".join(
        f'<r><s v="항목{i}"/><n v="{i * 10}"/></r>' for i in range(2, 2 + record_count)
    )
    cache_def_xml = _PIVOT_CACHE_DEF_TMPL.format(main=NS["main"], r=NS["r"], count=record_count)
    cache_records_xml = _PIVOT_CACHE_RECORDS_TMPL.format(main=NS["main"], count=record_count, records=records)
    rels_xml = _PIVOT_RELS_TMPL.format(pkgrel=NS["pkgrel"])

    pkg.put_xml("xl/pivotCache/pivotCacheDefinition1.xml", parse_xml(cache_def_xml.encode("utf-8")))
    pkg.put_xml("xl/pivotCache/pivotCacheRecords1.xml", parse_xml(cache_records_xml.encode("utf-8")))
    pkg.put_xml("xl/pivotCache/_rels/pivotCacheDefinition1.xml.rels", parse_xml(rels_xml.encode("utf-8")))

    # [Content_Types].xml에 두 파트 Override 추가
    ct_root = pkg.get_xml("[Content_Types].xml")
    for part_name, content_type in [
        ("/xl/pivotCache/pivotCacheDefinition1.xml",
         "application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheDefinition+xml"),
        ("/xl/pivotCache/pivotCacheRecords1.xml",
         "application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheRecords+xml"),
    ]:
        el = ct_root.makeelement(f"{{{NS['ct']}}}Override", {"PartName": part_name, "ContentType": content_type})
        ct_root.append(el)
    pkg.put_xml("[Content_Types].xml", ct_root)

    # workbook.xml.rels에 pivotCacheDefinition 관계 추가
    wb_rels = pkg.get_xml("xl/_rels/workbook.xml.rels")
    new_rid = "rIdPivot1"
    rel_el = wb_rels.makeelement(
        f"{{{NS['pkgrel']}}}Relationship",
        {
            "Id": new_rid,
            "Type": "http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheDefinition",
            "Target": "pivotCache/pivotCacheDefinition1.xml",
        },
    )
    wb_rels.append(rel_el)
    pkg.put_xml("xl/_rels/workbook.xml.rels", wb_rels)

    # workbook.xml에 <pivotCaches> 추가
    wb_root = pkg.get_xml("xl/workbook.xml")
    pivot_caches_el = wb_root.makeelement(f"{{{NS['main']}}}pivotCaches", {})
    pivot_cache_el = pivot_caches_el.makeelement(
        f"{{{NS['main']}}}pivotCache", {"cacheId": "1", f"{{{NS['r']}}}id": new_rid}
    )
    pivot_caches_el.append(pivot_cache_el)
    wb_root.append(pivot_caches_el)
    pkg.put_xml("xl/workbook.xml", wb_root)

    pkg.save(path)


# 6. 빈 도형 --------------------------------------------------------------------
_EMPTY_DRAWING_TMPL = """<xdr:wsDr xmlns:xdr="{xdr}" xmlns:a="{a}">
<xdr:twoCellAnchor>
  <xdr:from><xdr:col>5</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>5</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
  <xdr:to><xdr:col>6</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>6</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>
  <xdr:sp macro="" textlink="">
    <xdr:nvSpPr>
      <xdr:cNvPr id="2" name="EmptyShape1"/>
      <xdr:cNvSpPr/>
    </xdr:nvSpPr>
    <xdr:spPr>
      <a:xfrm><a:off x="0" y="0"/><a:ext cx="10" cy="10"/></a:xfrm>
      <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
      <a:noFill/>
      <a:ln><a:noFill/></a:ln>
    </xdr:spPr>
    <xdr:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="ko-KR"/></a:p></xdr:txBody>
  </xdr:sp>
  <xdr:clientData/>
</xdr:twoCellAnchor>
</xdr:wsDr>"""


def build_empty_shapes(path: Path, tmp_dir: Path) -> None:
    wb = _basic_workbook()
    plain_path = tmp_dir / "_plain_for_shapes.xlsx"
    wb.save(plain_path)

    pkg = OpcPackage(plain_path)

    drawing_xml = _EMPTY_DRAWING_TMPL.format(xdr=NS["xdr"], a=NS["a"])
    pkg.put_xml("xl/drawings/drawing1.xml", parse_xml(drawing_xml.encode("utf-8")))

    ct_root = pkg.get_xml("[Content_Types].xml")
    el = ct_root.makeelement(
        f"{{{NS['ct']}}}Override",
        {
            "PartName": "/xl/drawings/drawing1.xml",
            "ContentType": "application/vnd.openxmlformats-officedocument.drawing+xml",
        },
    )
    ct_root.append(el)
    pkg.put_xml("[Content_Types].xml", ct_root)

    sheet_rels_xml = f"""<Relationships xmlns="{NS['pkgrel']}">
<Relationship Id="rIdDrawing1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/>
</Relationships>"""
    pkg.put_xml("xl/worksheets/_rels/sheet1.xml.rels", parse_xml(sheet_rels_xml.encode("utf-8")))

    sheet_root = pkg.get_xml("xl/worksheets/sheet1.xml")
    drawing_ref_el = sheet_root.makeelement(f"{{{NS['main']}}}drawing", {f"{{{NS['r']}}}id": "rIdDrawing1"})
    sheet_root.append(drawing_ref_el)
    pkg.put_xml("xl/worksheets/sheet1.xml", sheet_root)

    pkg.save(path)


# 7. 미사용 외부링크 --------------------------------------------------------------
# 실사용 파일에서 발견된 패턴을 반영: sheetDataSet 대부분은 <sheetData sheetId="n"/>
# 처럼 행이 하나도 없는 빈 스텁이고, 딱 하나만 실제 캐시된 행을 가진다. 시트
# 이름 개수 자체(외부 워크북에 시트가 아주 많았던 흔적)만으로도 용량을 먹는다.
_EXTERNAL_LINK_TMPL = """<externalLink xmlns="{main}" xmlns:r="{r}">
<externalBook r:id="rIdBook{n}">
  <sheetNames>{sheet_names}</sheetNames>
  <sheetDataSet>
    <sheetData sheetId="0" refreshError="1">{rows}</sheetData>
    {empty_stubs}
  </sheetDataSet>
</externalBook>
</externalLink>"""

_EXTERNAL_LINK_RELS_TMPL = """<Relationships xmlns="{pkgrel}">
<Relationship Id="rIdBook{n}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath" Target="external_{n}.xlsx" TargetMode="External"/>
</Relationships>"""


def build_external_links(path: Path, tmp_dir: Path) -> None:
    wb = _basic_workbook()
    ws = wb.active
    ws["C1"] = "=[2]원본!A1"  # 두 번째 외부링크만 실제로 참조함 (첫 번째는 미사용)
    plain_path = tmp_dir / "_plain_for_extlinks.xlsx"
    wb.save(plain_path)

    pkg = OpcPackage(plain_path)

    row_cells = "".join(
        f'<row r="{r}"><cell r="A{r}"><v>{r * 10}</v></cell></row>' for r in range(1, 101)
    )
    sheet_names = "".join(f'<sheetName val="Sheet{i}"/>' for i in range(1, 51))
    empty_stubs = "".join(f'<sheetData sheetId="{i}"/>' for i in range(1, 50))

    for n in (1, 2):
        link_xml = _EXTERNAL_LINK_TMPL.format(
            main=NS["main"], r=NS["r"], n=n, rows=row_cells,
            sheet_names=sheet_names, empty_stubs=empty_stubs,
        )
        rels_xml = _EXTERNAL_LINK_RELS_TMPL.format(pkgrel=NS["pkgrel"], n=n)
        pkg.put_xml(f"xl/externalLinks/externalLink{n}.xml", parse_xml(link_xml.encode("utf-8")))
        pkg.put_xml(f"xl/externalLinks/_rels/externalLink{n}.xml.rels", parse_xml(rels_xml.encode("utf-8")))

    ct_root = pkg.get_xml("[Content_Types].xml")
    for n in (1, 2):
        el = ct_root.makeelement(
            f"{{{NS['ct']}}}Override",
            {
                "PartName": f"/xl/externalLinks/externalLink{n}.xml",
                "ContentType": "application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml",
            },
        )
        ct_root.append(el)
    pkg.put_xml("[Content_Types].xml", ct_root)

    wb_rels = pkg.get_xml("xl/_rels/workbook.xml.rels")
    for n in (1, 2):
        rel_el = wb_rels.makeelement(
            f"{{{NS['pkgrel']}}}Relationship",
            {
                "Id": f"rIdExt{n}",
                "Type": "http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLink",
                "Target": f"externalLinks/externalLink{n}.xml",
            },
        )
        wb_rels.append(rel_el)
    pkg.put_xml("xl/_rels/workbook.xml.rels", wb_rels)

    wb_root = pkg.get_xml("xl/workbook.xml")
    ext_refs_el = wb_root.makeelement(f"{{{NS['main']}}}externalReferences", {})
    for n in (1, 2):
        er = ext_refs_el.makeelement(
            f"{{{NS['main']}}}externalReference", {f"{{{NS['r']}}}id": f"rIdExt{n}"}
        )
        ext_refs_el.append(er)
    wb_root.append(ext_refs_el)
    pkg.put_xml("xl/workbook.xml", wb_root)

    pkg.save(path)


# 8. 전체 결합 (통합 테스트용) --------------------------------------------------
def build_combined(path: Path, tmp_dir: Path) -> None:
    wb = _basic_workbook()
    ws = wb.active

    fill = PatternFill(start_color="FFDDDDDD", end_color="FFDDDDDD", fill_type="solid")
    for row in range(1, 301):
        for col in range(1, 15):
            c = ws.cell(row=row, column=col)
            if c.value is None:
                c.fill = fill

    for i in range(1, 4):
        wb.defined_names[f"BadRef{i}"] = DefinedName(f"BadRef{i}", attr_text="#REF!")

    cf_fill = PatternFill(start_color="FFFF0000", end_color="FFFF0000", fill_type="solid")
    for rng in ["A2:A10", "B2:B10"]:
        rule = CellIsRule(operator="greaterThan", formula=["5"], fill=cf_fill)
        ws.conditional_formatting.add(rng, rule)

    img_path = tmp_dir / "combined_photo.jpg"
    img = Image.new("RGB", (2400, 1600), color=(120, 160, 200))
    img.save(img_path, format="JPEG", quality=95)
    from openpyxl.drawing.image import Image as XLImage

    xl_img = XLImage(str(img_path))
    xl_img.anchor = "H2"
    ws.add_image(xl_img)

    wb.save(path)


def main() -> None:
    SAMPLES_DIR.mkdir(parents=True, exist_ok=True)
    tmp_dir = SAMPLES_DIR / "_tmp"
    tmp_dir.mkdir(exist_ok=True)

    build_used_range_bloat(SAMPLES_DIR / "used_range_bloat.xlsx")
    build_image_bloat(SAMPLES_DIR / "image_bloat.xlsx", tmp_dir)
    build_orphan_names(SAMPLES_DIR / "orphan_names.xlsx")
    build_conditional_format_fragmented(SAMPLES_DIR / "cf_fragmented.xlsx")
    build_pivot_cache(SAMPLES_DIR / "pivot_cache.xlsx", tmp_dir)
    build_empty_shapes(SAMPLES_DIR / "empty_shapes.xlsx", tmp_dir)
    build_external_links(SAMPLES_DIR / "external_links.xlsx", tmp_dir)
    build_combined(SAMPLES_DIR / "combined.xlsx", tmp_dir)

    for f in SAMPLES_DIR.glob("*.xlsx"):
        print(f"{f.name}: {f.stat().st_size:,} bytes")


if __name__ == "__main__":
    main()

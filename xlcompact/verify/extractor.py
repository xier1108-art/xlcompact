"""처리 전/후 워크북에서 '데이터'(셀 값·수식)만 뽑아내는 스냅샷 추출기.
서식·색·테두리 등은 검증 대상이 아니다 — M2/M4/M5는 의도적으로 그런 것들을
바꾸므로, 여기서 그것까지 비교하면 정상 동작을 실패로 오판하게 된다."""
from __future__ import annotations

from dataclasses import dataclass, field

from xlcompact.constants import NS
from xlcompact.diagnosis.openpyxl_probe import parse_cell_ref
from xlcompact.xmlio.package import OpcPackage

CellTuple = tuple[str, str, str]  # (cell_ref, value_type, normalized_value)


@dataclass
class WorkbookSnapshot:
    sheet_names: list[str]
    # sheet_name -> list of CellTuple (extraction order; not yet sorted)
    sheet_cells: dict[str, list[CellTuple]] = field(default_factory=dict)


def map_sheets_to_parts(package: OpcPackage) -> list[tuple[str, str]]:
    """workbook.xml의 <sheets> 순서를 따라 [(시트이름, 워크시트파트경로), ...] 반환."""
    wb_root = package.get_xml("xl/workbook.xml")
    rels_root = None
    if package.has_part("xl/_rels/workbook.xml.rels"):
        rels_root = package.get_xml("xl/_rels/workbook.xml.rels")

    rid_to_target: dict[str, str] = {}
    if rels_root is not None:
        for rel in rels_root.findall(f"{{{NS['pkgrel']}}}Relationship"):
            rid_to_target[rel.get("Id")] = rel.get("Target")

    result = []
    sheets_el = wb_root.find(f"{{{NS['main']}}}sheets")
    if sheets_el is None:
        return result
    for sheet in sheets_el.findall(f"{{{NS['main']}}}sheet"):
        name = sheet.get("name")
        rid = sheet.get(f"{{{NS['r']}}}id")
        target = rid_to_target.get(rid)
        if not target:
            continue
        if target.startswith("/"):
            part_name = target.lstrip("/")
        else:
            part_name = f"xl/{target}"
        result.append((name, part_name))
    return result


def get_shared_strings(package: OpcPackage) -> list[str]:
    if not package.has_part("xl/sharedStrings.xml"):
        return []
    root = package.get_xml("xl/sharedStrings.xml")
    strings = []
    for si in root.findall(f"{{{NS['main']}}}si"):
        text = "".join(si.itertext())
        strings.append(text)
    return strings


def normalize_numeric(raw: str) -> str:
    try:
        return repr(round(float(raw), 9))
    except (TypeError, ValueError):
        return raw


def _extract_cell(c_el, shared_strings: list[str]) -> CellTuple | None:
    ref = c_el.get("r")
    if not ref:
        return None

    f_el = c_el.find(f"{{{NS['main']}}}f")
    if f_el is not None:
        formula_text = (f_el.text or "").strip()
        return (ref, "f", formula_text)

    is_el = c_el.find(f"{{{NS['main']}}}is")
    if is_el is not None:
        text = "".join(is_el.itertext())
        return (ref, "is", text)

    v_el = c_el.find(f"{{{NS['main']}}}v")
    if v_el is None:
        return None
    raw = v_el.text or ""
    t = c_el.get("t")
    if t == "s":
        try:
            idx = int(raw)
            text = shared_strings[idx] if 0 <= idx < len(shared_strings) else ""
        except ValueError:
            text = raw
        return (ref, "s", text)
    if t in (None, "n", "str"):
        return (ref, "n", normalize_numeric(raw))
    # b(boolean), e(error) 등은 원문 그대로 비교
    return (ref, t, raw)


def extract_sheet_cells(sheet_root, shared_strings: list[str]) -> list[CellTuple]:
    cells: list[CellTuple] = []
    for c_el in sheet_root.iter(f"{{{NS['main']}}}c"):
        tup = _extract_cell(c_el, shared_strings)
        if tup is not None:
            cells.append(tup)
    return cells


def extract_snapshot(package: OpcPackage) -> WorkbookSnapshot:
    shared_strings = get_shared_strings(package)
    sheet_map = map_sheets_to_parts(package)
    snapshot = WorkbookSnapshot(sheet_names=[name for name, _ in sheet_map])
    for name, part_name in sheet_map:
        if not package.has_part(part_name):
            snapshot.sheet_cells[name] = []
            continue
        sheet_root = package.get_xml(part_name)
        snapshot.sheet_cells[name] = extract_sheet_cells(sheet_root, shared_strings)
    return snapshot


def sort_key(cell_ref: str) -> tuple[int, int]:
    col, row = parse_cell_ref(cell_ref)
    return (row, col)

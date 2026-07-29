"""임베드된 실제 사진(xdr:pic)의 개수와 앵커 위치가 처리 전후 동일한지 대조한다.
이미지는 셀 값이 없으므로 hasher.py의 값 해시로는 검증할 수 없는 영역이다.
M1(이미지 재압축)은 이미지 바이트만 바꾸고 앵커는 절대 건드리지 않으므로,
앵커 위치는 항상 정확히 일치해야 한다 — 하나라도 달라지면 다른 모듈이
실수로 그림을 지우거나 옮긴 것이다."""
from __future__ import annotations

from collections import Counter

from xlcompact.constants import NS
from xlcompact.verify.extractor import map_sheets_to_parts
from xlcompact.xmlio.package import OpcPackage
from xlcompact.xmlio.relationships import get_relationships, resolve_relative_target

AnchorKey = tuple


def _find_sheet_drawing_part(package: OpcPackage, sheet_part_name: str) -> str | None:
    if not package.has_part(sheet_part_name):
        return None
    sheet_root = package.get_xml(sheet_part_name)
    drawing_el = sheet_root.find(f"{{{NS['main']}}}drawing")
    if drawing_el is None:
        return None
    rid = drawing_el.get(f"{{{NS['r']}}}id")
    rels = get_relationships(package, sheet_part_name)
    rel = rels.get(rid)
    if rel is None:
        return None
    _rel_type, target = rel
    return resolve_relative_target(sheet_part_name, target)


def _int_attr(el, name: str, default: int = 0) -> int:
    val = el.get(name)
    try:
        return int(val)
    except (TypeError, ValueError):
        return default


def _anchor_point(parent, tag: str) -> tuple[int, int, int, int]:
    el = parent.find(f"{{{NS['xdr']}}}{tag}")
    if el is None:
        return (0, 0, 0, 0)
    col = el.find(f"{{{NS['xdr']}}}col")
    col_off = el.find(f"{{{NS['xdr']}}}colOff")
    row = el.find(f"{{{NS['xdr']}}}row")
    row_off = el.find(f"{{{NS['xdr']}}}rowOff")
    return (
        int((col.text or "0")) if col is not None else 0,
        int((col_off.text or "0")) if col_off is not None else 0,
        int((row.text or "0")) if row is not None else 0,
        int((row_off.text or "0")) if row_off is not None else 0,
    )


def _extract_pic_anchors_from_drawing(drawing_root) -> list[AnchorKey]:
    anchors: list[AnchorKey] = []
    for anchor in drawing_root.findall(f"{{{NS['xdr']}}}twoCellAnchor"):
        if anchor.find(f"{{{NS['xdr']}}}pic") is None:
            continue
        anchors.append(("two", _anchor_point(anchor, "from"), _anchor_point(anchor, "to")))
    for anchor in drawing_root.findall(f"{{{NS['xdr']}}}oneCellAnchor"):
        if anchor.find(f"{{{NS['xdr']}}}pic") is None:
            continue
        ext = anchor.find(f"{{{NS['xdr']}}}ext")
        ext_key = (_int_attr(ext, "cx"), _int_attr(ext, "cy")) if ext is not None else (0, 0)
        anchors.append(("one", _anchor_point(anchor, "from"), ext_key))
    for anchor in drawing_root.findall(f"{{{NS['xdr']}}}absoluteAnchor"):
        if anchor.find(f"{{{NS['xdr']}}}pic") is None:
            continue
        pos = anchor.find(f"{{{NS['xdr']}}}pos")
        ext = anchor.find(f"{{{NS['xdr']}}}ext")
        pos_key = (_int_attr(pos, "x"), _int_attr(pos, "y")) if pos is not None else (0, 0)
        ext_key = (_int_attr(ext, "cx"), _int_attr(ext, "cy")) if ext is not None else (0, 0)
        anchors.append(("abs", pos_key, ext_key))
    return anchors


def extract_picture_anchors(package: OpcPackage) -> dict[str, list[AnchorKey]]:
    result: dict[str, list[AnchorKey]] = {}
    for sheet_name, sheet_part in map_sheets_to_parts(package):
        drawing_part = _find_sheet_drawing_part(package, sheet_part)
        if drawing_part is None or not package.has_part(drawing_part):
            result[sheet_name] = []
            continue
        drawing_root = package.get_xml(drawing_part)
        result[sheet_name] = _extract_pic_anchors_from_drawing(drawing_root)
    return result


def compare_image_anchors(
    before: dict[str, list[AnchorKey]], after: dict[str, list[AnchorKey]]
) -> list[str]:
    """불일치 사유 목록을 반환한다. 비어 있으면 통과."""
    mismatches: list[str] = []
    sheet_names = set(before) | set(after)
    for name in sorted(sheet_names):
        before_count = Counter(before.get(name, []))
        after_count = Counter(after.get(name, []))
        if before_count != after_count:
            mismatches.append(
                f"시트 '{name}': 이미지 앵커 불일치 (before={sum(before_count.values())}개, "
                f"after={sum(after_count.values())}개)"
            )
    return mismatches

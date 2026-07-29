"""M5 — 빈 도형 제거.

도형 삽입 후 내용을 지워도 XML 노드 자체는 남아 파일에 계속 쌓인다.
텍스트도 없고, 채우기도 없고, 테두리도 없고, 크기도 무시할 만한 도형만
제거 대상으로 삼는다 — 넷 중 하나라도 판단이 애매하면(스타일 참조가
있어서 실제로는 테마 채우기가 적용될 수도 있는 경우 등) 지우지 않는다.
실제 그림(xdr:pic)과 그룹 도형(xdr:grpSp)은 손대지 않는다.

이 모듈은 유일하게 관계 그래프(.rels)와 [Content_Types].xml까지 건드릴
수 있다 — 드로잉 파트가 완전히 비면 파트 자체를 지우고 그 관계도 정리해야
Excel이 "복구하시겠습니까?" 프롬프트를 띄우지 않는다."""
from __future__ import annotations

from xlcompact.constants import NS, SHAPE_TINY_EXTENT_EMU, qn
from xlcompact.modules.base import CleanupModule, ModuleResult
from xlcompact.verify.extractor import map_sheets_to_parts
from xlcompact.xmlio.package import OpcPackage
from xlcompact.xmlio.relationships import (
    get_relationships,
    remove_part_fully,
    remove_relationship,
    resolve_relative_target,
)

_ANCHOR_TAGS = (("twoCellAnchor", "two"), ("oneCellAnchor", "one"), ("absoluteAnchor", "abs"))
_SHAPE_TAGS = ("sp", "cxnSp")


def _has_text(shape_el) -> bool:
    tx_body = shape_el.find(qn("xdr:txBody"))
    if tx_body is None:
        return False
    for t in tx_body.iter(qn("a:t")):
        if t.text and t.text.strip():
            return True
    return False


def _has_visible_fill(shape_el) -> bool:
    sp_pr = shape_el.find(qn("xdr:spPr"))
    style_el = shape_el.find(qn("xdr:style"))
    if sp_pr is None:
        # spPr 자체가 없으면 스타일 참조 여부로 보수적으로 판단한다.
        return style_el is not None
    if sp_pr.find(qn("a:noFill")) is not None:
        return False
    solid = sp_pr.find(qn("a:solidFill"))
    if solid is not None:
        alpha_el = solid.find(f".//{{{NS['a']}}}alpha")
        if alpha_el is not None and alpha_el.get("val") == "0":
            return False
        return True
    other_fill_tags = {qn("a:gradFill"), qn("a:pattFill"), qn("a:blipFill"), qn("a:grpFill")}
    if any(child.tag in other_fill_tags for child in sp_pr):
        return True
    # spPr는 있지만 fill 요소가 전혀 없는 경우: 스타일 참조가 있으면 테마 채우기가
    # 적용될 수 있으니 보수적으로 '채워짐'으로 간주한다.
    return style_el is not None


def _has_visible_outline(shape_el) -> bool:
    sp_pr = shape_el.find(qn("xdr:spPr"))
    if sp_pr is None:
        return False
    ln = sp_pr.find(qn("a:ln"))
    if ln is None:
        return False
    return ln.find(qn("a:noFill")) is None


def _anchor_point(parent, tag: str) -> tuple[int, int, int, int]:
    el = parent.find(qn(f"xdr:{tag}"))
    if el is None:
        return (0, 0, 0, 0)

    def _int(child_tag: str) -> int:
        child = el.find(qn(f"xdr:{child_tag}"))
        try:
            return int((child.text or "0")) if child is not None else 0
        except ValueError:
            return 0

    return (_int("col"), _int("colOff"), _int("row"), _int("rowOff"))


def _extent_negligible(anchor, shape_el, kind: str) -> bool:
    sp_pr = shape_el.find(qn("xdr:spPr"))
    if sp_pr is not None:
        xfrm = sp_pr.find(qn("a:xfrm"))
        if xfrm is not None:
            ext = xfrm.find(qn("a:ext"))
            if ext is not None:
                cx = int(ext.get("cx", "0") or 0)
                cy = int(ext.get("cy", "0") or 0)
                return cx <= SHAPE_TINY_EXTENT_EMU and cy <= SHAPE_TINY_EXTENT_EMU

    if kind == "two":
        return _anchor_point(anchor, "from") == _anchor_point(anchor, "to")

    ext = anchor.find(qn("xdr:ext"))
    if ext is None:
        return False
    cx = int(ext.get("cx", "0") or 0)
    cy = int(ext.get("cy", "0") or 0)
    return cx <= SHAPE_TINY_EXTENT_EMU and cy <= SHAPE_TINY_EXTENT_EMU


def _is_removable(anchor, shape_el, kind: str) -> bool:
    return (
        not _has_text(shape_el)
        and not _has_visible_fill(shape_el)
        and not _has_visible_outline(shape_el)
        and _extent_negligible(anchor, shape_el, kind)
    )


class EmptyShapeRemovalModule(CleanupModule):
    module_id = "M5"
    label = "빈 도형 제거"

    def run(self, package: OpcPackage) -> ModuleResult:
        sheet_map = map_sheets_to_parts(package)

        shapes_removed_total = 0
        drawings_fully_removed = 0
        changed_any = False
        log_lines: list[str] = []

        for sheet_name, sheet_part in sheet_map:
            if not package.has_part(sheet_part):
                continue
            sheet_root = package.get_xml(sheet_part)
            drawing_el = sheet_root.find(qn("main:drawing"))
            if drawing_el is None:
                continue
            rid = drawing_el.get(f"{{{NS['r']}}}id")
            rels = get_relationships(package, sheet_part)
            rel = rels.get(rid)
            if rel is None:
                continue
            _rtype, target = rel
            drawing_part = resolve_relative_target(sheet_part, target)
            if not package.has_part(drawing_part):
                continue
            drawing_root = package.get_xml(drawing_part)

            removed_here = 0
            for tag, kind in _ANCHOR_TAGS:
                for anchor in list(drawing_root.findall(qn(f"xdr:{tag}"))):
                    shape_el = None
                    for shape_tag in _SHAPE_TAGS:
                        candidate = anchor.find(qn(f"xdr:{shape_tag}"))
                        if candidate is not None:
                            shape_el = candidate
                            break
                    if shape_el is None:
                        continue  # pic/grpSp/graphicFrame 등은 건드리지 않는다
                    if _is_removable(anchor, shape_el, kind):
                        drawing_root.remove(anchor)
                        removed_here += 1

            if removed_here == 0:
                continue

            changed_any = True
            shapes_removed_total += removed_here

            remaining_anchor_count = sum(
                len(drawing_root.findall(qn(f"xdr:{tag}"))) for tag, _kind in _ANCHOR_TAGS
            )

            if remaining_anchor_count == 0:
                remove_part_fully(package, drawing_part)
                remove_relationship(package, sheet_part, rid)
                sheet_root.remove(drawing_el)
                package.put_xml(sheet_part, sheet_root)
                drawings_fully_removed += 1
                log_lines.append(
                    f"  - {sheet_name}: 빈 도형 {removed_here}개 제거, 드로잉 파트 전체 삭제"
                )
            else:
                package.put_xml(drawing_part, drawing_root)
                log_lines.append(f"  - {sheet_name}: 빈 도형 {removed_here}개 제거")

        stats = {
            "shapes_removed": shapes_removed_total,
            "drawing_parts_fully_removed": drawings_fully_removed,
        }
        if not changed_any:
            return ModuleResult(self.module_id, changed=False, stats=stats)

        log_lines.insert(
            0,
            f"M5 빈 도형 제거: {shapes_removed_total}개 제거, "
            f"드로잉 파트 {drawings_fully_removed}개 완전 삭제",
        )
        return ModuleResult(self.module_id, changed=True, stats=stats, log_lines=log_lines)

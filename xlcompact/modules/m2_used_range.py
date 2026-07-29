"""M2 — 사용범위 절단.

Ctrl+End를 누르면 실제 데이터가 없는 곳까지 커서가 날아가는 현상의 원인을
고친다. 값/수식/인라인문자열이 있는 셀만 '데이터'로 간주하고, 그 범위보다
바깥에 있는 순수 서식 셀(값 없이 스타일 인덱스만 있는 셀)만 지운다.

데이터가 있는 셀은 이 모듈이 절대로 지우지 않는다 — 이게 가장 중요한
불변식이다. 그리고 병합셀·이름정의·조건부서식·표(Table)가 참조하는 범위는
실제 데이터가 없어도 '구조적으로 필요한 범위'로 보고 절단 대상에서
제외한다(합집합으로 보호)."""
from __future__ import annotations

import re

from xlcompact.constants import NS, qn
from xlcompact.diagnosis.openpyxl_probe import (
    Extent,
    col_num_to_letters,
    compute_real_extent,
    parse_cell_ref,
)
from xlcompact.modules.base import CleanupModule, ModuleResult
from xlcompact.verify.extractor import map_sheets_to_parts
from xlcompact.xmlio.package import OpcPackage
from xlcompact.xmlio.relationships import get_relationships, resolve_relative_target

_DATA_TAGS = {qn("main:v"), qn("main:f"), qn("main:is")}
_WHOLE_ROW_OR_COL_RE = re.compile(r"^\$?[A-Z]+:\$?[A-Z]+$|^\$?\d+:\$?\d+$")

# 엑셀 워크시트의 실제 물리적 한계. 이 범위를 벗어난 '참조'는 진짜 셀 참조일 수
# 없으므로 (예: 오래 방치된 견적파일에 남은 깨진 이름정의 텍스트가 우연히
# "SheetName!QHTJS2EKS" 처럼 셀 참조 패턴과 비슷하게 생긴 경우) 보호 대상으로
# 삼지 않고 무시한다. 이 가드가 없으면 그런 쓰레기 텍스트를 진짜 범위로 오인해
# dimension을 "A1:QHTJS22" 같은 손상된 값으로 써버리는 사고가 난다.
_MAX_EXCEL_COL = 16384  # XFD
_MAX_EXCEL_ROW = 1048576


class _UnsafeToTrim(Exception):
    """전체 열/행 참조처럼 안전하게 바운딩박스로 환원할 수 없는 구조를 만났을 때."""


def _range_end_point(token: str) -> tuple[int, int]:
    token = token.strip().replace("$", "")
    if not token:
        raise ValueError("empty range token")
    if _WHOLE_ROW_OR_COL_RE.match(token):
        raise _UnsafeToTrim(f"whole row/col reference: {token}")
    end = token.split(":", 1)[-1]
    col, row = parse_cell_ref(end)
    if col > _MAX_EXCEL_COL or row > _MAX_EXCEL_ROW:
        raise ValueError(f"엑셀 유효 범위를 벗어난 참조: {token} -> col={col}, row={row}")
    return col, row


def _extent_from_tokens(tokens: list[str]) -> Extent:
    max_col = max_row = 0
    for tok in tokens:
        if not tok:
            continue
        try:
            col, row = _range_end_point(tok)
        except _UnsafeToTrim:
            raise
        except ValueError:
            # 형식이 안 맞거나 엑셀 범위를 벗어난 토큰은 보호 근거로 쓰지 않고 무시한다.
            continue
        max_col = max(max_col, col)
        max_row = max(max_row, row)
    return Extent(max_row, max_col)


def _merge_cells_extent(sheet_root) -> Extent:
    merge_cells_el = sheet_root.find(qn("main:mergeCells"))
    if merge_cells_el is None:
        return Extent(0, 0)
    tokens = [mc.get("ref") for mc in merge_cells_el.findall(qn("main:mergeCell")) if mc.get("ref")]
    return _extent_from_tokens(tokens)


def _conditional_formatting_extent(sheet_root) -> Extent:
    tokens: list[str] = []
    for cf in sheet_root.iter(qn("main:conditionalFormatting")):
        sqref = cf.get("sqref") or ""
        tokens.extend(sqref.split())
    return _extent_from_tokens(tokens)


def _defined_names_extent(workbook_root, sheet_name: str) -> Extent:
    escaped = re.escape(sheet_name)
    # 끝에 (?![A-Za-z0-9]) 경계를 둬서, 셀 참조처럼 보이는 부분 뒤에 문자/숫자가
    # 더 붙어 있는 경우(진짜 참조가 아니라 우연히 패턴이 일치한 깨진 텍스트)는
    # 아예 매치되지 않게 한다.
    pattern = re.compile(
        rf"(?:'{escaped}'|{escaped})!(\$?[A-Z]+\$?\d+(?::\$?[A-Z]+\$?\d+)?)(?![A-Za-z0-9])"
    )
    tokens: list[str] = []
    for dn in workbook_root.iter(qn("main:definedName")):
        text = dn.text or ""
        tokens.extend(pattern.findall(text))
    return _extent_from_tokens(tokens)


def _table_extent(package: OpcPackage, sheet_part: str, sheet_root) -> Extent:
    if sheet_root.find(qn("main:tableParts")) is None:
        return Extent(0, 0)
    rels = get_relationships(package, sheet_part)
    tokens: list[str] = []
    table_parts_el = sheet_root.find(qn("main:tableParts"))
    for tp in table_parts_el.findall(qn("main:tablePart")):
        rid = tp.get(f"{{{NS['r']}}}id")
        rel = rels.get(rid)
        if rel is None:
            continue
        _rtype, target = rel
        table_part_name = resolve_relative_target(sheet_part, target)
        if not package.has_part(table_part_name):
            continue
        table_root = package.get_xml(table_part_name)
        ref = table_root.get("ref")
        if ref:
            tokens.append(ref)
    return _extent_from_tokens(tokens)


def _union(*extents: Extent) -> Extent:
    return Extent(max(e.max_row for e in extents), max(e.max_col for e in extents))


class UsedRangeTrimModule(CleanupModule):
    module_id = "M2"
    label = "사용범위 절단"

    def run(self, package: OpcPackage) -> ModuleResult:
        workbook_root = package.get_xml("xl/workbook.xml")
        sheet_map = map_sheets_to_parts(package)

        rows_removed_total = 0
        cells_removed_total = 0
        sheets_changed = 0
        sheets_skipped_unsafe = 0
        log_lines: list[str] = []

        for sheet_name, sheet_part in sheet_map:
            if not package.has_part(sheet_part):
                continue
            sheet_root = package.get_xml(sheet_part)

            real_extent = compute_real_extent(sheet_root)

            try:
                protected = _union(
                    _merge_cells_extent(sheet_root),
                    _conditional_formatting_extent(sheet_root),
                    _defined_names_extent(workbook_root, sheet_name),
                    _table_extent(package, sheet_part, sheet_root),
                )
            except _UnsafeToTrim:
                sheets_skipped_unsafe += 1
                continue

            target = _union(real_extent, protected)

            dim_el = sheet_root.find(qn("main:dimension"))
            declared = None
            if dim_el is not None and dim_el.get("ref") and ":" in dim_el.get("ref"):
                try:
                    _, end = dim_el.get("ref").split(":", 1)
                    ecol, erow = parse_cell_ref(end)
                    declared = Extent(erow, ecol)
                except ValueError:
                    declared = None

            if declared is not None and declared.max_row <= target.max_row and declared.max_col <= target.max_col:
                # 이미 실제 범위 안쪽이면 절단할 게 없다.
                continue

            sheet_data_el = sheet_root.find(qn("main:sheetData"))
            if sheet_data_el is None:
                continue

            rows_removed = 0
            cells_removed = 0

            for row_el in list(sheet_data_el.findall(qn("main:row"))):
                row_num_attr = row_el.get("r")
                try:
                    row_num = int(row_num_attr) if row_num_attr else 0
                except ValueError:
                    continue

                if row_num > target.max_row:
                    for c_el in list(row_el.findall(qn("main:c"))):
                        has_data = any(child.tag in _DATA_TAGS for child in c_el)
                        if not has_data:
                            row_el.remove(c_el)
                            cells_removed += 1
                    if len(row_el.findall(qn("main:c"))) == 0:
                        sheet_data_el.remove(row_el)
                        rows_removed += 1
                else:
                    trimmed_any = False
                    for c_el in list(row_el.findall(qn("main:c"))):
                        ref = c_el.get("r")
                        if not ref:
                            continue
                        try:
                            col, _row = parse_cell_ref(ref)
                        except ValueError:
                            continue
                        if col <= target.max_col:
                            continue
                        has_data = any(child.tag in _DATA_TAGS for child in c_el)
                        if has_data:
                            continue
                        row_el.remove(c_el)
                        cells_removed += 1
                        trimmed_any = True
                    if trimmed_any:
                        remaining_cols = []
                        for c_el in row_el.findall(qn("main:c")):
                            ref = c_el.get("r")
                            if ref:
                                try:
                                    remaining_cols.append(parse_cell_ref(ref)[0])
                                except ValueError:
                                    pass
                        if remaining_cols:
                            row_el.set(
                                "spans", f"{min(remaining_cols)}:{max(remaining_cols)}"
                            )
                        elif "spans" in row_el.attrib:
                            del row_el.attrib["spans"]

            if rows_removed == 0 and cells_removed == 0 and declared is None:
                continue

            new_dim_ref = f"A1:{col_num_to_letters(target.max_col)}{target.max_row}" if target.max_row else "A1:A1"
            if dim_el is not None:
                dim_el.set("ref", new_dim_ref)

            package.put_xml(sheet_part, sheet_root)
            sheets_changed += 1
            rows_removed_total += rows_removed
            cells_removed_total += cells_removed
            old_ref = declared and f"{declared.max_row}x{declared.max_col}" or "?"
            log_lines.append(
                f"  - {sheet_name}: 선언범위 {old_ref} -> {new_dim_ref} "
                f"(행 {rows_removed}개, 서식전용 셀 {cells_removed}개 제거)"
            )

        stats = {
            "sheets_changed": sheets_changed,
            "rows_removed": rows_removed_total,
            "style_only_cells_removed": cells_removed_total,
            "sheets_skipped_unsafe": sheets_skipped_unsafe,
        }
        if sheets_changed == 0:
            return ModuleResult(self.module_id, changed=False, stats=stats)

        log_lines.insert(
            0,
            f"M2 사용범위 절단: {sheets_changed}개 시트, 총 행 {rows_removed_total}개, "
            f"서식전용 셀 {cells_removed_total}개 제거",
        )
        return ModuleResult(self.module_id, changed=True, stats=stats, log_lines=log_lines)

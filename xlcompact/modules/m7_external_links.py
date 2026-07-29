"""M7 — 미사용 외부링크 정리.

오래전에 다른 엑셀 파일(단가표, 설계조건표 등)을 참조했던 흔적이 셀 수식이나
이름정의 어디에도 더 이상 남아있지 않은데, 그 외부 파일의 흔적 전체가
xl/externalLinks/externalLinkN.xml 안에 그대로 남아있는 경우가 있다. 이
흔적은 두 가지 형태로 쌓인다 — (1) 마지막으로 열었을 때의 셀 값 스냅샷
(sheetDataSet 안의 row/cell), (2) 외부 파일이 가진 시트 이름·개수 목록
(sheetNames + 시트별 sheetData 스텁 — 외부 워크북에 시트가 수천 개면 이
목록만으로도 수백KB가 된다, 실제로 목격된 사례). 수년간 복사·붙여넣기를
거친 견적/설계변경 파일에서는 이게 전체 용량의 절반 이상을 차지하기도 한다.

살아있는 수식이나 이름정의가 하나라도 참조하는 외부링크는 절대 건드리지
않는다 — 정리하면 다음에 새로고침하기 전까지 해당 수식이 화면에 빈 값으로
보일 수 있기 때문이다. 완전히 참조되지 않는 외부링크만 정리 대상이며, 그
경우엔 (1)과 (2) 둘 다 비운다 — 아무도 그 외부링크의 몇 번째 시트를
참조하는 formula도 없으므로 시트 이름 목록 자체도 더 이상 의미가 없다.

외부링크 파트 자체나 workbook.xml의 externalReferences 목록 순서는 절대
건드리지 않는다 — 수식 안의 [N] 인덱스는 그 목록의 위치로 정해지므로,
중간 항목을 통째로 지우면 뒤에 남은 살아있는 참조들의 인덱스가 전부
틀어져 수식이 다른 외부파일을 가리키게 되는 사고로 이어진다. 그래서 M3처럼
항목을 삭제하는 대신, M6처럼 내용물만 비우는 방식을 쓴다."""
from __future__ import annotations

import re

from xlcompact.constants import NS, qn
from xlcompact.modules.base import CleanupModule, ModuleResult
from xlcompact.xmlio.package import OpcPackage
from xlcompact.xmlio.relationships import get_relationships, resolve_relative_target

_BRACKET_INDEX_RE = re.compile(r"\[(\d+)\]")


def _scan_text_for_indices(text: str | None, indices: set[int]) -> None:
    if not text:
        return
    for m in _BRACKET_INDEX_RE.findall(text):
        indices.add(int(m))


def _collect_used_external_ref_indices(package: OpcPackage) -> set[int]:
    """[N] 형태로 외부링크를 참조하는 자리를 워크시트 수식/조건부서식/
    데이터유효성검사와 이름정의 전체에서 훑는다."""
    indices: set[int] = set()

    for part in package.list_parts(prefix="xl/worksheets/"):
        if not part.endswith(".xml"):
            continue
        root = package.get_xml(part)
        for f_el in root.iter(qn("main:f")):
            _scan_text_for_indices(f_el.text, indices)
        for tag in ("main:formula1", "main:formula2", "main:formula"):
            for el in root.iter(qn(tag)):
                _scan_text_for_indices(el.text, indices)

    wb_root = package.get_xml("xl/workbook.xml")
    for dn in wb_root.iter(qn("main:definedName")):
        _scan_text_for_indices(dn.text, indices)

    return indices


def _external_reference_parts(package: OpcPackage) -> list[tuple[int, str]]:
    """workbook.xml의 <externalReferences> 순서대로 (1부터 시작하는 인덱스,
    대상 파트 이름)을 반환한다. 이 순서가 수식의 [N] 인덱스와 대응하므로
    절대 재정렬하지 않는다."""
    wb_root = package.get_xml("xl/workbook.xml")
    ext_refs_el = wb_root.find(qn("main:externalReferences"))
    if ext_refs_el is None:
        return []
    rels = get_relationships(package, "xl/workbook.xml")
    result: list[tuple[int, str]] = []
    for i, er in enumerate(ext_refs_el.findall(qn("main:externalReference")), start=1):
        rid = er.get(f"{{{NS['r']}}}id")
        rel = rels.get(rid)
        if rel is None:
            continue
        _rel_type, target = rel
        target_part = resolve_relative_target("xl/workbook.xml", target)
        result.append((i, target_part))
    return result


def _clear_external_book(root) -> tuple[int, int, int]:
    """전혀 참조되지 않는 외부링크 파트의 내용을 '최소 1개'만 남기고 비운다.

    완전히 0개로 비우면(<sheetDataSet/>처럼 자식이 하나도 없는 상태) 일부
    파서(openpyxl 등)가 빈 시퀀스를 None으로 다루다가 파싱에 실패하고,
    Excel도 이를 손상으로 판단해 복구 모드로 열면서 서식을 비롯한 다른
    내용까지 함께 날려버리는 사고로 이어진다는 게 실사용 파일에서 확인됐다.
    그래서 sheetName·sheetData 둘 다 정확히 1개씩만 남긴다 — 파서가 기대하는
    '비어있지 않은 시퀀스'는 만족시키면서, 실제 블로트 원인이었던 수천 개의
    나머지 항목은 제거한다. 반환값: (지운 sheetName 개수, 지운 sheetData
    스텁 개수, 지운 row 개수)."""
    names_removed = 0
    stubs_removed = 0
    rows_removed = 0

    for sheet_names_el in root.iter(qn("main:sheetNames")):
        children = sheet_names_el.findall(qn("main:sheetName"))
        for child in children[1:]:
            sheet_names_el.remove(child)
            names_removed += 1

    for sheet_data_set in root.iter(qn("main:sheetDataSet")):
        sheet_data_children = sheet_data_set.findall(qn("main:sheetData"))
        for sheet_data in sheet_data_children:
            rows = sheet_data.findall(qn("main:row"))
            rows_removed += len(rows)
            for row_el in rows:
                sheet_data.remove(row_el)
        for extra in sheet_data_children[1:]:
            sheet_data_set.remove(extra)
            stubs_removed += 1

    return names_removed, stubs_removed, rows_removed


class ExternalLinkCacheModule(CleanupModule):
    module_id = "M7"
    label = "미사용 외부링크 정리"

    def run(self, package: OpcPackage) -> ModuleResult:
        ext_refs = _external_reference_parts(package)
        if not ext_refs:
            return ModuleResult(self.module_id, changed=False, stats={"links_cleared": 0})

        used_indices = _collect_used_external_ref_indices(package)

        cleared = 0
        bytes_before_total = 0
        bytes_after_total = 0
        log_lines: list[str] = []

        for index, target_part in ext_refs:
            if index in used_indices:
                continue  # 살아있는 참조는 절대 건드리지 않는다
            if not package.has_part(target_part):
                continue

            before_bytes = len(package.get_bytes(target_part))
            root = package.get_xml(target_part)

            names_removed, stubs_removed, rows_removed = _clear_external_book(root)
            if names_removed == 0 and stubs_removed == 0 and rows_removed == 0:
                continue

            package.put_xml(target_part, root)
            after_bytes = len(package.get_bytes(target_part))

            cleared += 1
            bytes_before_total += before_bytes
            bytes_after_total += after_bytes
            log_lines.append(
                f"  - {target_part} (미사용 외부참조 [{index}]): "
                f"시트이름 {names_removed}개, 시트데이터 {stubs_removed}개(행 {rows_removed}개 포함) 비움, "
                f"{before_bytes:,} -> {after_bytes:,} bytes"
            )

        stats = {
            "links_cleared": cleared,
            "links_total": len(ext_refs),
            "links_still_used": len(used_indices),
            "bytes_before": bytes_before_total,
            "bytes_after": bytes_after_total,
        }
        if cleared == 0:
            return ModuleResult(self.module_id, changed=False, stats=stats)

        log_lines.insert(
            0,
            f"M7 미사용 외부링크 정리: {cleared}/{len(ext_refs)}개 정리, "
            f"{bytes_before_total:,} -> {bytes_after_total:,} bytes",
        )
        return ModuleResult(self.module_id, changed=True, stats=stats, log_lines=log_lines)

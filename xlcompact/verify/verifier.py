"""검증 레이어의 최종 판정. 이 프로그램이 신뢰할 수 있는 이유가 여기 있다:
처리 전/후를 각각 독립적으로 재추출해서 대조하므로, 정리 모듈이 스스로
"성공했다"고 보고하는 걸 그대로 믿지 않는다.

속도를 위한 지름길 하나: 시트 파트의 바이트가 원본과 한 글자도 다르지 않고
공유 문자열표(sharedStrings)도 같으면 그 시트의 셀 값은 같을 수밖에 없으므로
파싱·추출을 건너뛴다. 이 판단도 모듈의 자기보고가 아니라 실제 바이트 비교에
근거한다. 수백만 셀짜리 시트도 정리 모듈이 손대지 않았다면 비용이 0이 된다."""
from __future__ import annotations

from dataclasses import dataclass, field

from xlcompact.verify.extractor import extract_sheet_cells, get_shared_strings, map_sheets_to_parts
from xlcompact.verify.hasher import hash_sheet_cells
from xlcompact.verify.image_compare import compare_image_anchors, extract_picture_anchors
from xlcompact.xmlio.package import OpcPackage

_SHARED_STRINGS = "xl/sharedStrings.xml"


@dataclass
class VerificationResult:
    passed: bool
    mismatches: list[str] = field(default_factory=list)


def _bytes_or_none(package: OpcPackage, part: str) -> bytes | None:
    return package.current_bytes(part) if package.has_part(part) else None


def _sheet_hash(package: OpcPackage, part: str, shared_strings: list[str]) -> str:
    if not package.has_part(part):
        return hash_sheet_cells([])
    return hash_sheet_cells(extract_sheet_cells(package.get_xml(part), shared_strings))


def verify_package(before: OpcPackage, after: OpcPackage) -> VerificationResult:
    mismatches: list[str] = []

    before_map = map_sheets_to_parts(before)
    after_map = map_sheets_to_parts(after)
    before_names = [name for name, _ in before_map]
    after_names = [name for name, _ in after_map]

    if before_names != after_names:
        mismatches.append(f"시트 이름 목록이 달라졌습니다: {before_names} -> {after_names}")
    else:
        same_strings = _bytes_or_none(before, _SHARED_STRINGS) == _bytes_or_none(after, _SHARED_STRINGS)
        before_strings: list[str] | None = None
        after_strings: list[str] | None = None
        for (name, before_part), (_, after_part) in zip(before_map, after_map):
            if same_strings and _bytes_or_none(before, before_part) == _bytes_or_none(after, after_part):
                continue
            if before_strings is None:
                before_strings = get_shared_strings(before)
                after_strings = get_shared_strings(after)
            if _sheet_hash(before, before_part, before_strings) != _sheet_hash(after, after_part, after_strings):
                mismatches.append(f"시트 '{name}'의 셀 값/수식이 처리 전후 다릅니다")

    mismatches.extend(
        compare_image_anchors(extract_picture_anchors(before), extract_picture_anchors(after))
    )
    return VerificationResult(passed=not mismatches, mismatches=mismatches)

"""M3 — 안 쓰이는 이름정의 정리.

두 종류의 죽은 이름정의를 지운다.

1. **#REF! 오류** — 시트가 삭제되거나 참조 범위가 지워지면 이름정의
   (definedName)의 수식이 '#REF!'로 남는다. 이건 확실히 죽은 참조다.
2. **어떤 살아있는 수식도 참조하지 않는 이름정의** — #REF! 오류는 없지만
   (겉보기엔 멀쩡한 범위를 가리키지만) 워크시트의 어떤 셀 수식도 그 이름을
   호출하지 않는 경우. 견적/설계변경 파일처럼 수년간 다른 파일에서
   복사·붙여넣기를 반복한 워크북에는 이런 이름이 수천 개씩 쌓이는 경우가
   흔하다 — 사용자가 엑셀 이름관리자에서 수동으로 정리할 때 지우는 것도
   대부분 이 부류다.

셀 값·수식은 이름정의와 무관하므로(검증 레이어가 보는 대상이 아님) 둘 다
지워도 데이터 손실 위험은 없다. 다만 다른 수식이 그 이름을 텍스트로
참조하고 있으면(#REF! 이름이라도) 실수로 지우면 안 되므로 그 경우엔 삭제를
보류하고 로그에 '수동 확인 필요'로 남긴다."""
from __future__ import annotations

import re

from xlcompact.constants import qn
from xlcompact.modules.base import CleanupModule, ModuleResult
from xlcompact.xmlio.package import OpcPackage

_REF_ERROR = "#REF!"


def _is_special_name(name: str) -> bool:
    return name.startswith("_xlnm.")


_TOKEN_RE = re.compile(r"\w+", re.UNICODE)


def _collect_worksheet_reference_tokens(package: OpcPackage) -> set[str]:
    """워크시트 전체 수식에서 식별자 토큰을 한 번만 훑어 집합으로 만든다.
    이름정의가 수천 개인 실사용 파일에서, 이름마다 매번 전체 수식을 정규식으로
    다시 훑으면(O(이름수 × 수식수)) 처리 시간이 수 분~수십 분까지 치솟는다.
    한 번의 순회로 토큰 집합을 만들어두면 이름별 조회가 O(1)로 끝난다."""
    tokens: set[str] = set()
    for part in package.list_parts(prefix="xl/worksheets/"):
        if not part.endswith(".xml"):
            continue
        root = package.get_xml(part)
        for f_el in root.iter(qn("main:f")):
            if f_el.text:
                tokens.update(t.upper() for t in _TOKEN_RE.findall(f_el.text))
    return tokens


def _is_referenced_elsewhere(name: str, reference_tokens: set[str]) -> bool:
    return name.upper() in reference_tokens


class OrphanNamesModule(CleanupModule):
    module_id = "M3"
    label = "안 쓰이는 이름정의 정리"

    def run(self, package: OpcPackage) -> ModuleResult:
        wb_root = package.get_xml("xl/workbook.xml")
        defined_names_el = wb_root.find(qn("main:definedNames"))
        if defined_names_el is None or len(defined_names_el) == 0:
            return ModuleResult(self.module_id, changed=False, stats={"names_removed": 0})

        reference_tokens = _collect_worksheet_reference_tokens(package)

        removed_ref_error: list[tuple[str, str]] = []
        removed_unused: list[tuple[str, str]] = []
        flagged: list[tuple[str, str]] = []

        for dn in list(defined_names_el.findall(qn("main:definedName"))):
            name = dn.get("name") or ""
            text = dn.text or ""
            is_referenced = _is_referenced_elsewhere(name, reference_tokens)

            if _is_special_name(name):
                # 인쇄영역 등 엑셀 내부 예약 이름은 수식이 직접 호출하지 않는 게
                # 정상이므로 '미사용' 규칙을 적용하지 않는다. 완전히 #REF!일
                # 때만(부분적으로 유효한 범위가 섞인 경우는 보존) 제거한다.
                if text.strip() == _REF_ERROR:
                    defined_names_el.remove(dn)
                    removed_ref_error.append((name, text))
                continue

            has_ref_error = _REF_ERROR in text
            if has_ref_error:
                if is_referenced:
                    flagged.append((name, text))
                    continue
                defined_names_el.remove(dn)
                removed_ref_error.append((name, text))
                continue

            if not is_referenced:
                defined_names_el.remove(dn)
                removed_unused.append((name, text))

        total_removed = len(removed_ref_error) + len(removed_unused)
        if total_removed == 0:
            return ModuleResult(
                self.module_id,
                changed=False,
                stats={"names_removed": 0, "names_flagged_skipped": len(flagged)},
                log_lines=[
                    f"M3 이름정의 정리: 대상 없음 (보류 {len(flagged)}개)"
                ] if flagged else [],
            )

        if len(defined_names_el) == 0:
            wb_root.remove(defined_names_el)
        package.put_xml("xl/workbook.xml", wb_root)

        log_lines = [
            f"M3 이름정의 정리: {total_removed}개 삭제 "
            f"(#REF! 오류 {len(removed_ref_error)}개, 미사용 {len(removed_unused)}개)"
        ]
        if removed_ref_error:
            log_lines.append("  [#REF! 오류]")
            for name, text in removed_ref_error:
                log_lines.append(f"  - {name} = {text}")
        if removed_unused:
            log_lines.append("  [어떤 수식도 참조하지 않음]")
            for name, text in removed_unused:
                log_lines.append(f"  - {name} = {text}")
        if flagged:
            log_lines.append(f"  (참조 중이라 보류: {len(flagged)}개)")
            for name, text in flagged:
                log_lines.append(f"  - {name} = {text} (다른 수식이 참조 중, 수동 확인 필요)")

        return ModuleResult(
            self.module_id,
            changed=True,
            stats={
                "names_removed": total_removed,
                "names_removed_ref_error": len(removed_ref_error),
                "names_removed_unused": len(removed_unused),
                "names_flagged_skipped": len(flagged),
            },
            log_lines=log_lines,
        )

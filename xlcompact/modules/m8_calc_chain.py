"""M8 — 계산순서 캐시(calcChain.xml) 제거.

calcChain.xml은 엑셀이 '어떤 셀을 어떤 순서로 다시 계산했는지' 기억해두는
캐시다. 수식이 많은 공사 내역서에서는 정리 후 남은 용량의 10%를 차지하기도
했다. 없으면 엑셀이 파일을 열 때 자동으로 다시 만들기 때문에 지워도 수식이나
계산 결과는 달라지지 않는다(엑셀 자신도 캐시가 셀과 안 맞으면 버리고 새로
만든다). 대신 다음에 열었다 닫을 때 엑셀이 '변경 내용을 저장할까요?'라고
물을 수 있다."""
from __future__ import annotations

from xlcompact.modules.base import CleanupModule, ModuleResult
from xlcompact.xmlio.package import OpcPackage
from xlcompact.xmlio.relationships import (
    get_relationships,
    remove_part_fully,
    remove_relationship,
    resolve_relative_target,
)

CALC_CHAIN_PART = "xl/calcChain.xml"


class CalcChainModule(CleanupModule):
    module_id = "M8"
    label = "계산순서 캐시 제거"

    def run(self, package: OpcPackage) -> ModuleResult:
        if not package.has_part(CALC_CHAIN_PART):
            return ModuleResult(self.module_id, changed=False, stats={"bytes_removed": 0})

        size = len(package.get_bytes(CALC_CHAIN_PART))
        for rid, (_rel_type, target) in get_relationships(package, "xl/workbook.xml").items():
            if resolve_relative_target("xl/workbook.xml", target) == CALC_CHAIN_PART:
                remove_relationship(package, "xl/workbook.xml", rid)
        remove_part_fully(package, CALC_CHAIN_PART)

        return ModuleResult(
            self.module_id,
            changed=True,
            stats={"bytes_removed": size},
            log_lines=[
                f"M8 계산순서 캐시 제거: calcChain.xml {size:,} bytes 삭제 "
                "(엑셀이 다음에 열 때 자동으로 다시 만듭니다)"
            ],
        )

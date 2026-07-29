"""M6 — 피벗캐시 해제.

피벗 테이블은 원본 데이터의 스냅샷(레코드)을 xl/pivotCache/pivotCacheRecordsN.xml에
통째로 한 번 더 저장해둔다. refreshOnLoad="1"을 켜면 Excel이 파일을 열 때
원본 데이터에서 캐시를 다시 만들어주므로, 저장된 레코드는 지워도 안전하다.
피벗 테이블 레이아웃(pivotTables/*)은 건드리지 않는다."""
from __future__ import annotations

from xlcompact.modules.base import CleanupModule, ModuleResult
from xlcompact.xmlio.package import OpcPackage
from xlcompact.xmlio.relationships import get_relationships, resolve_relative_target

_RECORDS_REL_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheRecords"


class PivotCacheModule(CleanupModule):
    module_id = "M6"
    label = "피벗캐시 해제"

    def run(self, package: OpcPackage) -> ModuleResult:
        def_parts = [
            p
            for p in package.list_parts(prefix="xl/pivotCache/")
            if p.endswith(".xml") and "pivotCacheDefinition" in p
        ]
        if not def_parts:
            return ModuleResult(self.module_id, changed=False, stats={"pivot_caches_detached": 0})

        detached = 0
        bytes_before = 0
        bytes_after = 0
        log_lines: list[str] = []

        for def_part in def_parts:
            bytes_before += len(package.get_bytes(def_part))
            def_root = package.get_xml(def_part)
            def_root.set("refreshOnLoad", "1")
            package.put_xml(def_part, def_root)

            rels = get_relationships(package, def_part)
            records_part = None
            for _rid, (rtype, target) in rels.items():
                if rtype == _RECORDS_REL_TYPE:
                    records_part = resolve_relative_target(def_part, target)
                    break

            record_count_before = 0
            if records_part and package.has_part(records_part):
                bytes_before += len(package.get_bytes(records_part))
                rec_root = package.get_xml(records_part)
                record_count_before = len(rec_root)
                for child in list(rec_root):
                    rec_root.remove(child)
                rec_root.set("count", "0")
                package.put_xml(records_part, rec_root)
                bytes_after += len(package.get_bytes(records_part))

            detached += 1
            detail = (
                f"레코드 {record_count_before}개 비움"
                if records_part
                else "레코드 파트 없음 (정의만 refreshOnLoad 설정)"
            )
            log_lines.append(f"  - {def_part}: refreshOnLoad=1 설정, {detail}")

        log_lines.insert(0, f"M6 피벗캐시 해제: {detached}개 캐시 처리")

        return ModuleResult(
            self.module_id,
            changed=True,
            stats={
                "pivot_caches_detached": detached,
                "bytes_before": bytes_before,
                "bytes_after": bytes_after,
            },
            log_lines=log_lines,
        )

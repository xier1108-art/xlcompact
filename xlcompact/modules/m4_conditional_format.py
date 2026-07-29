"""M4 — 조건부서식 병합.

복사·붙여넣기를 반복하면 완전히 같은 규칙(type/operator/dxfId/수식)이
서로 다른 sqref 범위마다 별도의 <conditionalFormatting> 블록으로 쌓인다.
규칙이 완전히 동일한 블록들을 찾아 sqref만 합쳐 하나로 줄인다 — 규칙
내용이 조금이라도 다르면(오탐 방지를 위해) 절대 병합하지 않는다."""
from __future__ import annotations

from xlcompact.constants import qn
from xlcompact.modules.base import CleanupModule, ModuleResult
from xlcompact.xmlio.package import OpcPackage


def _rule_signature(rule_el) -> tuple:
    formulas = tuple((f.text or "") for f in rule_el.findall(qn("main:formula")))
    return (
        rule_el.get("type"),
        rule_el.get("operator"),
        rule_el.get("dxfId"),
        rule_el.get("stopIfTrue"),
        formulas,
    )


def _block_signature(cf_el) -> tuple:
    rules = tuple(_rule_signature(r) for r in cf_el.findall(qn("main:cfRule")))
    return tuple(sorted(rules, key=repr))


class ConditionalFormatMergeModule(CleanupModule):
    module_id = "M4"
    label = "조건부서식 병합"

    def run(self, package: OpcPackage) -> ModuleResult:
        sheet_parts = [
            p for p in package.list_parts(prefix="xl/worksheets/") if p.endswith(".xml")
        ]

        total_groups_merged = 0
        total_blocks_removed = 0
        changed_any = False
        log_lines: list[str] = []

        for sheet_part in sheet_parts:
            root = package.get_xml(sheet_part)
            cf_blocks = root.findall(qn("main:conditionalFormatting"))
            if len(cf_blocks) < 2:
                continue

            groups: dict[tuple, list] = {}
            for cf in cf_blocks:
                sig = _block_signature(cf)
                groups.setdefault(sig, []).append(cf)

            sheet_changed = False
            for blocks in groups.values():
                if len(blocks) < 2:
                    continue
                survivor = blocks[0]
                merged_tokens: list[str] = []
                for block in blocks:
                    for token in (block.get("sqref") or "").split():
                        if token not in merged_tokens:
                            merged_tokens.append(token)
                survivor.set("sqref", " ".join(merged_tokens))
                for block in blocks[1:]:
                    block.getparent().remove(block)
                    total_blocks_removed += 1
                total_groups_merged += 1
                sheet_changed = True

            if sheet_changed:
                priority = 1
                for rule in root.iter(qn("main:cfRule")):
                    rule.set("priority", str(priority))
                    priority += 1
                package.put_xml(sheet_part, root)
                changed_any = True
                log_lines.append(f"  - {sheet_part}: 중복 규칙 그룹 병합")

        stats = {"groups_merged": total_groups_merged, "blocks_removed": total_blocks_removed}
        if not changed_any:
            return ModuleResult(self.module_id, changed=False, stats=stats)

        log_lines.insert(
            0,
            f"M4 조건부서식 병합: {total_groups_merged}개 그룹, "
            f"{total_blocks_removed}개 블록 제거",
        )
        return ModuleResult(self.module_id, changed=True, stats=stats, log_lines=log_lines)

"""진단 결과를 7개 정리 모듈(M1~M7)에 대한 원인 판정으로 종합한다.
파일을 열지 않는 1단계(inspector)와, 크기가 큰 파트만 골라 여는 2단계
(openpyxl_probe)를 조합해서 각 모듈이 적용 대상인지, 기본으로 체크해줄지를
결정한다."""
from __future__ import annotations

import re
import zipfile
from dataclasses import dataclass, field

from lxml import etree

from xlcompact.constants import NS, qn
from xlcompact.diagnosis import openpyxl_probe as probe
from xlcompact.diagnosis.inspector import PartSize, list_part_sizes, total_file_size

MODULE_LABELS = {
    "M1": "이미지 재압축",
    "M2": "사용범위 절단",
    "M3": "안 쓰이는 이름정의 정리",
    "M4": "조건부서식 병합",
    "M5": "빈 도형 제거",
    "M6": "피벗캐시 해제",
    "M7": "미사용 외부링크 캐시 정리",
    "M8": "계산순서 캐시 제거",
}

_TOKEN_RE = re.compile(r"\w+", re.UNICODE)


def human_size(num_bytes: float) -> str:
    """사람이 읽기 좋은 크기 표기 (1,234,567 -> '1.2MB')."""
    for unit, scale in (("GB", 1024**3), ("MB", 1024**2), ("KB", 1024)):
        if num_bytes >= scale:
            return f"{num_bytes / scale:.1f}{unit}"
    return f"{int(num_bytes)}B"

# 이 정도는 넘어야 '유의미한 블로트'로 판단 (바이트)
_MEDIA_THRESHOLD = 150_000
_EXTERNAL_LINKS_THRESHOLD = 100_000
_CALC_CHAIN_THRESHOLD = 30_000
_USED_RANGE_RATIO_THRESHOLD = 4  # 선언범위 셀 수 / 실제데이터 셀 수 비율


@dataclass
class BloatProfile:
    module_id: str
    label: str
    evidence: str
    estimated_impact_bytes: int
    default_on: bool


@dataclass
class ProfileResult:
    file_path: str
    total_size: int
    ranked_parts: list[PartSize]
    modules: list[BloatProfile] = field(default_factory=list)

    def module(self, module_id: str) -> BloatProfile:
        return next(m for m in self.modules if m.module_id == module_id)


def _read_xml(zf: zipfile.ZipFile, name: str) -> etree._Element | None:
    try:
        data = zf.read(name)
    except KeyError:
        return None
    return etree.fromstring(data)


def classify(path: str) -> ProfileResult:
    parts = list_part_sizes(path)
    parts_by_name = {p.name: p for p in parts}
    total = total_file_size(path)

    profiles: dict[str, BloatProfile] = {
        mid: BloatProfile(mid, label, "해당 없음", 0, False)
        for mid, label in MODULE_LABELS.items()
    }

    with zipfile.ZipFile(path, "r") as zf:
        # M1 이미지
        media_parts = [p for p in parts if p.name.startswith("xl/media/")]
        media_total = sum(p.compressed_size for p in media_parts)
        if media_total >= _MEDIA_THRESHOLD:
            profiles["M1"] = BloatProfile(
                "M1", MODULE_LABELS["M1"],
                f"그림 {len(media_parts)}장 · {human_size(media_total)}",
                media_total, True,
            )

        # M6 피벗캐시
        pivot_parts = [p for p in parts if p.name.startswith("xl/pivotCache/")]
        if pivot_parts:
            pivot_total = sum(p.compressed_size for p in pivot_parts)
            profiles["M6"] = BloatProfile(
                "M6", MODULE_LABELS["M6"],
                f"피벗 캐시 {human_size(pivot_total)}",
                pivot_total, True,
            )

        # M2 사용범위 과잉 / M4 조건부서식 파편화 / M3 미사용 이름정의 판정에
        # 쓸 수식 토큰 — 모든 시트를 열어 한 번에 훑는다. (셀 순회는 lxml C
        # 파서 기준 대용량 시트에서도 수 초 이내로 끝나고, 조건부서식
        # 파편화는 작은 시트에서도 발생할 수 있어 크기로 거르지 않는다)
        sheet_parts = [
            p for p in parts
            if p.name.startswith("xl/worksheets/") and p.name.endswith(".xml")
        ]
        m2_evidence = []
        m2_impact = 0
        m4_groups_total = 0
        m4_impact = 0
        formula_tokens: set[str] = set()
        for sp in sheet_parts:
            sheet_root = _read_xml(zf, sp.name)
            if sheet_root is None:
                continue
            declared = probe.get_declared_dimension(sheet_root)
            real = probe.compute_real_extent(sheet_root)
            if declared and not real.is_empty():
                declared_cells = declared.max_row * declared.max_col
                real_cells = real.max_row * real.max_col
                if real_cells > 0 and declared_cells / real_cells >= _USED_RANGE_RATIO_THRESHOLD:
                    m2_evidence.append(sp.name)
                    m2_impact += sp.compressed_size

            frag_groups = probe.count_conditional_formatting_fragmentation(sheet_root)
            if frag_groups > 0:
                m4_groups_total += frag_groups
                m4_impact += sp.compressed_size // 4  # 조건부서식은 시트 파트의 일부일 뿐

            for f_el in sheet_root.iter(qn("main:f")):
                if f_el.text:
                    formula_tokens.update(t.upper() for t in _TOKEN_RE.findall(f_el.text))

        # M3 안 쓰이는 이름정의 — #REF! 오류가 확실한 것과, 오류는 없지만
        # 어떤 수식도 참조하지 않는 것 둘 다 센다.
        wb_root = _read_xml(zf, "xl/workbook.xml")
        if wb_root is not None:
            ref_error_count = 0
            unused_count = 0
            for dn in wb_root.iter(qn("main:definedName")):
                name = dn.get("name") or ""
                text = dn.text or ""
                if name.startswith("_xlnm."):
                    if text.strip() == "#REF!":
                        ref_error_count += 1
                    continue
                if "#REF!" in text:
                    ref_error_count += 1
                elif name.upper() not in formula_tokens:
                    unused_count += 1
            total_names = ref_error_count + unused_count
            if total_names > 0:
                wb_size = parts_by_name.get("xl/workbook.xml")
                impact = wb_size.compressed_size if wb_size else 0
                profiles["M3"] = BloatProfile(
                    "M3", MODULE_LABELS["M3"],
                    f"오류 난 이름 {ref_error_count:,}개 · 안 쓰는 이름 {unused_count:,}개",
                    impact, True,
                )

        if m2_evidence:
            profiles["M2"] = BloatProfile(
                "M2", MODULE_LABELS["M2"],
                f"시트 {len(m2_evidence)}개에서 데이터 밖까지 서식이 퍼져 있음",
                m2_impact, True,
            )
        if m4_groups_total > 0:
            profiles["M4"] = BloatProfile(
                "M4", MODULE_LABELS["M4"],
                f"합칠 수 있는 중복 규칙 {m4_groups_total}묶음",
                m4_impact, True,
            )

        # M5 빈 도형
        drawing_parts = [
            p for p in parts if p.name.startswith("xl/drawings/") and p.name.endswith(".xml")
        ]
        m5_empty_total = 0
        m5_impact = 0
        for dp in drawing_parts:
            drawing_root = _read_xml(zf, dp.name)
            if drawing_root is None:
                continue
            empty_count, _pic_count = probe.count_shape_candidates(drawing_root)
            if empty_count > 0:
                m5_empty_total += empty_count
                m5_impact += dp.compressed_size
        if m5_empty_total > 0:
            profiles["M5"] = BloatProfile(
                "M5", MODULE_LABELS["M5"], f"보이지 않는 빈 도형 {m5_empty_total}개", m5_impact, True,
            )

        # M7 외부링크 — 존재 여부와 크기만 우선 확인한다. 실제로 쓰이는지
        # 안 쓰이는지 정밀 판정은(전체 수식 스캔이 필요해 비용이 큼) 모듈
        # 실행 시점에 한다; 진단은 "확인해볼 가치가 있는가"만 빠르게 알려준다.
        ext_link_parts = [
            p for p in parts
            if p.name.startswith("xl/externalLinks/") and p.name.endswith(".xml")
            and "_rels" not in p.name
        ]
        ext_link_total = sum(p.compressed_size for p in ext_link_parts)
        if ext_link_total >= _EXTERNAL_LINKS_THRESHOLD:
            profiles["M7"] = BloatProfile(
                "M7", MODULE_LABELS["M7"],
                f"다른 파일 연결 흔적 {len(ext_link_parts)}개 · {human_size(ext_link_total)}",
                ext_link_total, True,
            )

        # M8 계산순서 캐시
        calc_chain = parts_by_name.get("xl/calcChain.xml")
        if calc_chain is not None and calc_chain.compressed_size >= _CALC_CHAIN_THRESHOLD:
            profiles["M8"] = BloatProfile(
                "M8", MODULE_LABELS["M8"],
                f"계산 캐시 {human_size(calc_chain.compressed_size)}",
                calc_chain.compressed_size, True,
            )

    ordered = [profiles[mid] for mid in MODULE_LABELS]
    return ProfileResult(file_path=str(path), total_size=total, ranked_parts=parts, modules=ordered)

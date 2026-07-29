"""2단계 진단: 1단계에서 용량이 큰 것으로 지목된 파트만 열어 내용을 가볍게
들여다본다. (이름은 계획서의 openpyxl_probe를 따르지만, 실제로는 openpyxl보다
정밀하고 빠른 lxml 직접 파싱을 사용한다 — openpyxl은 진단 단계에서 굳이
전체 워크북 모델을 메모리에 올릴 필요가 없다.)

여기서 계산하는 '실제 데이터 범위' 로직은 M2(사용범위 절단) 모듈이 실제로
셀을 지울 때 쓰는 것과 동일한 정의를 공유해야 진단 결과와 실제 정리 결과가
어긋나지 않는다. 그래서 modules/m2_used_range.py가 이 모듈의 compute_real_extent를
그대로 재사용한다."""
from __future__ import annotations

import re
from dataclasses import dataclass

from lxml import etree

from xlcompact.constants import NS

_CELL_REF_RE = re.compile(r"^([A-Z]+)(\d+)$")
_DATA_TAGS = {f"{{{NS['main']}}}v", f"{{{NS['main']}}}f", f"{{{NS['main']}}}is"}


def col_letters_to_num(letters: str) -> int:
    n = 0
    for ch in letters:
        n = n * 26 + (ord(ch) - ord("A") + 1)
    return n


def col_num_to_letters(n: int) -> str:
    letters = ""
    while n > 0:
        n, rem = divmod(n - 1, 26)
        letters = chr(rem + ord("A")) + letters
    return letters


def parse_cell_ref(ref: str) -> tuple[int, int]:
    """'B7' -> (col=2, row=7)"""
    m = _CELL_REF_RE.match(ref)
    if not m:
        raise ValueError(f"invalid cell ref: {ref}")
    return col_letters_to_num(m.group(1)), int(m.group(2))


@dataclass(frozen=True)
class Extent:
    max_row: int
    max_col: int

    def is_empty(self) -> bool:
        return self.max_row == 0 or self.max_col == 0


def compute_real_extent(sheet_root: etree._Element) -> Extent:
    """v/f/is(값·수식·인라인문자열)를 가진 셀만 '데이터'로 간주해 바운딩박스를 계산.
    서식만 있는 셀(스타일 인덱스만 있고 값 없음)은 데이터로 치지 않는다 —
    그게 바로 이 모듈이 찾아내려는 '사용범위 과잉' 블로트 자체이기 때문이다."""
    max_row = 0
    max_col = 0
    for c in sheet_root.iter(f"{{{NS['main']}}}c"):
        has_data = any(child.tag in _DATA_TAGS for child in c)
        if not has_data:
            continue
        ref = c.get("r")
        if not ref:
            continue
        try:
            col, row = parse_cell_ref(ref)
        except ValueError:
            continue
        max_row = max(max_row, row)
        max_col = max(max_col, col)
    return Extent(max_row, max_col)


def get_declared_dimension(sheet_root: etree._Element) -> Extent | None:
    dim = sheet_root.find(f"{{{NS['main']}}}dimension")
    if dim is None:
        return None
    ref = dim.get("ref")
    if not ref or ":" not in ref:
        return None
    try:
        _, end = ref.split(":", 1)
        col, row = parse_cell_ref(end)
        return Extent(row, col)
    except ValueError:
        return None


def count_defined_names_with_ref_error(workbook_root: etree._Element) -> int:
    count = 0
    for dn in workbook_root.iter(f"{{{NS['main']}}}definedName"):
        text = dn.text or ""
        if "#REF!" in text:
            count += 1
    return count


def count_conditional_formatting_fragmentation(sheet_root: etree._Element) -> int:
    """동일한 규칙(type/operator/dxfId/formula)을 공유하는데 sqref만 다른
    conditionalFormatting 블록이 몇 그룹이나 있는지 센다 (M4가 병합할 후보 수)."""
    groups: dict[tuple, int] = {}
    for cf in sheet_root.iter(f"{{{NS['main']}}}conditionalFormatting"):
        rules_sig = []
        for rule in cf.findall(f"{{{NS['main']}}}cfRule"):
            formulas = tuple(
                (f.text or "") for f in rule.findall(f"{{{NS['main']}}}formula")
            )
            rules_sig.append(
                (
                    rule.get("type"),
                    rule.get("operator"),
                    rule.get("dxfId"),
                    rule.get("stopIfTrue"),
                    formulas,
                )
            )
        sig = tuple(rules_sig)
        groups[sig] = groups.get(sig, 0) + 1
    return sum(1 for count in groups.values() if count > 1)


def count_shape_candidates(drawing_root: etree._Element) -> tuple[int, int]:
    """(빈 도형으로 보이는 sp 개수, pic 개수)를 대략적으로 센다 — M5의 정밀한
    판정 알고리즘과는 별개로, 진단 화면에 보여줄 근사치."""
    pic_count = len(list(drawing_root.iter(f"{{{NS['xdr']}}}pic")))
    empty_sp_count = 0
    for sp in drawing_root.iter(f"{{{NS['xdr']}}}sp"):
        tx_body = sp.find(f"{{{NS['xdr']}}}txBody")
        has_text = False
        if tx_body is not None:
            for t in tx_body.iter(f"{{{NS['a']}}}t"):
                if t.text and t.text.strip():
                    has_text = True
                    break
        sp_pr = sp.find(f"{{{NS['xdr']}}}spPr")
        no_fill = sp_pr is not None and sp_pr.find(f"{{{NS['a']}}}noFill") is not None
        if not has_text and no_fill:
            empty_sp_count += 1
    return empty_sp_count, pic_count

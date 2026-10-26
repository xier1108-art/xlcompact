"""추출된 셀 스냅샷을 결정적으로 SHA-256 해시로 만든다.

문서 순서 그대로 해시한다. 정리 모듈은 값이 있는 셀의 순서를 절대 바꾸지
않으므로(M2는 서식전용 셀만 지우고, 서식전용 셀은 애초에 해시 대상이 아니다)
정렬할 필요가 없다. 만약 어떤 모듈이 순서를 바꾸면 검증이 실패하는데, 이는
안전한 방향의 오판이다. 수백만 셀 파일에서 정렬 비용을 없애기 위한 선택이다."""
from __future__ import annotations

import hashlib

from xlcompact.verify.extractor import WorkbookSnapshot

_FIELD_SEP = "\x1e"
_ITEM_SEP = "\x1f"


def hash_sheet_cells(cells: list[tuple[str, str, str]]) -> str:
    digest = hashlib.sha256()
    for ref, vtype, val in cells:
        digest.update(f"{ref}{_FIELD_SEP}{vtype}{_FIELD_SEP}{val}{_ITEM_SEP}".encode("utf-8"))
    return digest.hexdigest()


def hash_sheet_names(names: list[str]) -> str:
    payload = _ITEM_SEP.join(names)
    return hashlib.sha256(payload.encode("utf-8")).hexdigest()


def hash_snapshot(snapshot: WorkbookSnapshot) -> dict[str, str]:
    """{'__sheet_names__': hash, sheet_name: hash, ...} 형태로 반환."""
    result = {"__sheet_names__": hash_sheet_names(snapshot.sheet_names)}
    for name in snapshot.sheet_names:
        result[name] = hash_sheet_cells(snapshot.sheet_cells.get(name, []))
    return result

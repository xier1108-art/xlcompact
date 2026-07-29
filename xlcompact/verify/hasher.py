"""추출된 셀 스냅샷을 결정적으로(순서 무관하게) SHA-256 해시로 정규화한다."""
from __future__ import annotations

import hashlib

from xlcompact.verify.extractor import WorkbookSnapshot, sort_key

_FIELD_SEP = "\x1e"
_ITEM_SEP = "\x1f"


def hash_sheet_cells(cells: list[tuple[str, str, str]]) -> str:
    sorted_cells = sorted(cells, key=lambda t: sort_key(t[0]))
    payload = _ITEM_SEP.join(
        f"{ref}{_FIELD_SEP}{vtype}{_FIELD_SEP}{val}" for ref, vtype, val in sorted_cells
    )
    return hashlib.sha256(payload.encode("utf-8")).hexdigest()


def hash_sheet_names(names: list[str]) -> str:
    payload = _ITEM_SEP.join(names)
    return hashlib.sha256(payload.encode("utf-8")).hexdigest()


def hash_snapshot(snapshot: WorkbookSnapshot) -> dict[str, str]:
    """{'__sheet_names__': hash, sheet_name: hash, ...} 형태로 반환."""
    result = {"__sheet_names__": hash_sheet_names(snapshot.sheet_names)}
    for name in snapshot.sheet_names:
        result[name] = hash_sheet_cells(snapshot.sheet_cells.get(name, []))
    return result

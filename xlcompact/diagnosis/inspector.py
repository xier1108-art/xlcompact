"""1단계 진단: zip 파트별 용량만 읽는다. 내용은 열지 않으므로 위험이 0이다."""
from __future__ import annotations

import zipfile
from dataclasses import dataclass
from pathlib import Path


@dataclass(frozen=True)
class PartSize:
    name: str
    compressed_size: int
    uncompressed_size: int


def list_part_sizes(path: str | Path) -> list[PartSize]:
    """압축된(실제 파일에 기여하는) 크기 기준 내림차순으로 정렬된 파트 목록."""
    with zipfile.ZipFile(path, "r") as zf:
        parts = [
            PartSize(info.filename, info.compress_size, info.file_size)
            for info in zf.infolist()
        ]
    parts.sort(key=lambda p: p.compressed_size, reverse=True)
    return parts


def total_file_size(path: str | Path) -> int:
    return Path(path).stat().st_size

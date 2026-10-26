"""xlsx(OPC/ZIP) 패키지를 열고, 필요한 파트만 골라 수정하고, 나머지는 원본 그대로
보존한 채 다시 압축하는 저수준 플러밍.

핵심 불변식: get_xml()/put_xml()로 손댄 파트만 재직렬화되고, 나머지 파트는
원본 zip에서 읽은 바이트를 한 글자도 바꾸지 않고 그대로 다시 쓴다. 이 불변식이
깨지면(openpyxl로 전체를 다시 저장하는 것과 같은 방식이 되면) 차트/피벗/매크로가
조용히 사라질 수 있으므로 이 파일이 전체 프로그램의 안전성 기반이다.
"""
from __future__ import annotations

import os
import tempfile
import zipfile
from pathlib import Path

from lxml import etree

from xlcompact.xmlio.fsutil import retry_on_lock
from xlcompact.xmlio.xml_utils import parse_xml, serialize_xml


class OpcPackage:
    def __init__(self, source_path: str | Path):
        self.source_path = Path(source_path)
        self._order: list[str] = []
        self._parts: dict[str, bytes] = {}
        self._xml_cache: dict[str, etree._Element] = {}
        self._dirty: set[str] = set()
        self._removed: set[str] = set()

        retry_on_lock(self._read_all)

    def _read_all(self) -> None:
        self._order.clear()
        self._parts.clear()
        with zipfile.ZipFile(self.source_path, "r") as zf:
            for info in zf.infolist():
                name = info.filename
                self._order.append(name)
                self._parts[name] = zf.read(name)

    # -- discovery -----------------------------------------------------
    def list_parts(self, prefix: str = "") -> list[str]:
        return [
            name
            for name in self._order
            if name not in self._removed and name.startswith(prefix)
        ]

    def has_part(self, name: str) -> bool:
        return name in self._parts and name not in self._removed

    # -- raw bytes access ------------------------------------------------
    def get_bytes(self, name: str) -> bytes:
        if name not in self._parts or name in self._removed:
            raise KeyError(f"part not found: {name}")
        return self._parts[name]

    def put_bytes(self, name: str, data: bytes) -> None:
        is_new = name not in self._parts
        self._parts[name] = data
        self._xml_cache.pop(name, None)
        self._dirty.add(name)
        self._removed.discard(name)
        if is_new:
            self._order.append(name)

    def remove_part(self, name: str) -> None:
        self._removed.add(name)
        self._xml_cache.pop(name, None)
        self._dirty.discard(name)

    # -- XML access --------------------------------------------------------
    def get_xml(self, name: str) -> etree._Element:
        if name in self._xml_cache:
            return self._xml_cache[name]
        root = parse_xml(self.get_bytes(name))
        self._xml_cache[name] = root
        return root

    def put_xml(self, name: str, root: etree._Element) -> None:
        self._xml_cache[name] = root
        self._parts[name] = serialize_xml(root)
        self._dirty.add(name)
        self._removed.discard(name)
        if name not in self._order:
            self._order.append(name)

    def mark_dirty(self, name: str) -> None:
        """get_xml()로 얻은 트리를 in-place로 수정만 하고 put_xml을 안 불렀을 때,
        저장 시점에 캐시된 트리로부터 다시 직렬화하도록 표시한다."""
        self._dirty.add(name)

    # -- save --------------------------------------------------------------
    def save(self, dest_path: str | Path) -> None:
        """dest_path에 원자적으로 저장한다: 같은 디렉터리에 임시 파일로 먼저 쓰고
        os.replace로 교체하므로, 쓰는 도중 실패해도 dest_path가 반쯤 쓰인 상태로
        남지 않는다."""
        # dirty로 표시됐지만 캐시 트리만 바뀌고 put_xml을 안 부른 파트를 직렬화
        for name in list(self._dirty):
            if name in self._xml_cache and name not in self._removed:
                self._parts[name] = serialize_xml(self._xml_cache[name])

        dest_path = Path(dest_path)
        dest_path.parent.mkdir(parents=True, exist_ok=True)
        fd, tmp_name = tempfile.mkstemp(
            suffix=".xlsx.tmp", dir=str(dest_path.parent)
        )
        os.close(fd)
        try:
            with zipfile.ZipFile(
                tmp_name, "w", compression=zipfile.ZIP_DEFLATED
            ) as zf:
                for name in self._order:
                    if name in self._removed:
                        continue
                    zf.writestr(name, self._parts[name])
            retry_on_lock(os.replace, tmp_name, dest_path)
        except BaseException:
            if os.path.exists(tmp_name):
                retry_on_lock(os.remove, tmp_name)
            raise

    def current_bytes(self, name: str) -> bytes:
        """지금 저장한다면 이 파트에 쓰일 바이트. 검증 레이어가 '바이트가 원본과
        같으면 내용도 같다'는 지름길을 쓸 때 필요하다(디스크에 쓰지 않음)."""
        if name not in self._parts or name in self._removed:
            raise KeyError(f"part not found: {name}")
        if name in self._dirty and name in self._xml_cache:
            return serialize_xml(self._xml_cache[name])
        return self._parts[name]

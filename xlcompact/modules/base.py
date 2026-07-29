"""모든 정리 모듈이 공유하는 인터페이스."""
from __future__ import annotations

from abc import ABC, abstractmethod
from dataclasses import dataclass, field

from xlcompact.xmlio.package import OpcPackage


@dataclass
class ModuleResult:
    module_id: str
    changed: bool
    stats: dict = field(default_factory=dict)
    log_lines: list[str] = field(default_factory=list)


class CleanupModule(ABC):
    module_id: str
    label: str

    @abstractmethod
    def run(self, package: OpcPackage) -> ModuleResult:
        """package를 in-place로 수정한다 (OpcPackage.put_xml/remove_part 등을 통해).
        원본 파일은 이 시점에 아직 디스크에 쓰이지 않은 상태이므로 안전하다."""
        raise NotImplementedError

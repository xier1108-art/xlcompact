"""검증 레이어의 최종 판정. 이 프로그램이 신뢰할 수 있는 이유가 여기 있다:
처리 전/후를 각각 독립적으로 재추출해서 대조하므로, 정리 모듈이 스스로
"성공했다"고 보고하는 걸 그대로 믿지 않는다."""
from __future__ import annotations

from dataclasses import dataclass, field

from xlcompact.verify.extractor import extract_snapshot
from xlcompact.verify.hasher import hash_snapshot
from xlcompact.verify.image_compare import compare_image_anchors, extract_picture_anchors
from xlcompact.xmlio.package import OpcPackage


@dataclass
class VerificationResult:
    passed: bool
    mismatches: list[str] = field(default_factory=list)


def verify_package(before: OpcPackage, after: OpcPackage) -> VerificationResult:
    mismatches: list[str] = []

    before_snapshot = extract_snapshot(before)
    after_snapshot = extract_snapshot(after)
    before_hashes = hash_snapshot(before_snapshot)
    after_hashes = hash_snapshot(after_snapshot)

    if before_hashes["__sheet_names__"] != after_hashes["__sheet_names__"]:
        mismatches.append(
            f"시트 이름 목록이 달라졌습니다: {before_snapshot.sheet_names} -> "
            f"{after_snapshot.sheet_names}"
        )
    else:
        for name in before_snapshot.sheet_names:
            if before_hashes.get(name) != after_hashes.get(name):
                mismatches.append(f"시트 '{name}'의 셀 값/수식이 처리 전후 다릅니다")

    before_anchors = extract_picture_anchors(before)
    after_anchors = extract_picture_anchors(after)
    mismatches.extend(compare_image_anchors(before_anchors, after_anchors))

    return VerificationResult(passed=not mismatches, mismatches=mismatches)

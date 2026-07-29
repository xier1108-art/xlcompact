"""6개 정리 모듈을 고정된 순서로 실행하고, 매 모듈 후 체크포인트를 남기고,
마지막에 전체 검증을 통과해야만 결과 파일을 확정한다. 이 파일이 "원본은
절대 건드리지 않는다"는 약속을 실제로 지키는 곳이다."""
from __future__ import annotations

import hashlib
import io
import zipfile
from pathlib import Path

from xlcompact.constants import CLEANED_SUFFIX, LOG_SUFFIX
from xlcompact.modules.base import CleanupModule
from xlcompact.modules.m1_images import ImageRecompressModule
from xlcompact.modules.m2_used_range import UsedRangeTrimModule
from xlcompact.modules.m3_orphan_names import OrphanNamesModule
from xlcompact.modules.m4_conditional_format import ConditionalFormatMergeModule
from xlcompact.modules.m5_empty_shapes import EmptyShapeRemovalModule
from xlcompact.modules.m6_pivot_cache import PivotCacheModule
from xlcompact.modules.m7_external_links import ExternalLinkCacheModule
from xlcompact.pipeline.report import ProcessingReport
from xlcompact.verify.extractor import extract_snapshot
from xlcompact.verify.hasher import hash_snapshot
from xlcompact.verify.image_compare import extract_picture_anchors
from xlcompact.verify.verifier import verify_package
from xlcompact.xmlio.package import OpcPackage

# M3가 먼저 죽은 이름정의를 지워야 M7이 "이제 아무도 참조 안 하는 외부링크"를
# 더 많이 찾아낼 수 있다. 관계 그래프를 건드리는 M5는 그 다음에, 이미지는
# 가장 느린 작업이라 마지막에.
FIXED_ORDER = ["M3", "M7", "M5", "M2", "M4", "M6", "M1"]

_MODULE_CLASSES: dict[str, type[CleanupModule]] = {
    "M1": ImageRecompressModule,
    "M2": UsedRangeTrimModule,
    "M3": OrphanNamesModule,
    "M4": ConditionalFormatMergeModule,
    "M5": EmptyShapeRemovalModule,
    "M6": PivotCacheModule,
    "M7": ExternalLinkCacheModule,
}


def build_module_registry() -> dict[str, CleanupModule]:
    return {mid: cls() for mid, cls in _MODULE_CLASSES.items()}


def _checkpoint_hash(package: OpcPackage) -> dict[str, str]:
    hashes = hash_snapshot(extract_snapshot(package))
    anchors = extract_picture_anchors(package)
    anchors_repr = repr(sorted((name, tuple(sorted(v))) for name, v in anchors.items()))
    hashes["__images__"] = hashlib.sha256(anchors_repr.encode("utf-8")).hexdigest()
    return hashes


def _openpyxl_sanity_check(package: OpcPackage) -> str | None:
    """openpyxl(우리와 완전히 독립된 별도 파서)로 결과를 열어봐서 구조적으로
    말이 되는지 이중 확인한다. 우리 자체 해시 검증은 셀 값·수식만 보므로,
    실제로 겪었던 사고(외부링크의 sheetDataSet을 완전히 비웠더니 스키마상
    빈 시퀀스를 허용하지 않는 파서가 있어 Excel이 복구 모드로 열면서 서식을
    통째로 날려버린 일)처럼 값 해시는 통과하지만 구조 자체가 깨진 경우를
    이 검사 없이는 잡아낼 수 없다. 실패 시 사유 문자열, 성공 시 None."""
    try:
        import openpyxl
    except ImportError:
        return None

    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        for name, data in package.snapshot_bytes().items():
            zf.writestr(name, data)
    buf.seek(0)
    try:
        openpyxl.load_workbook(buf, read_only=True, data_only=False)
        return None
    except Exception as exc:
        return f"{type(exc).__name__}: {exc}"


def _find_culprit(checkpoints: list[tuple[str, dict[str, str]]]) -> str | None:
    if len(checkpoints) < 2:
        return None
    prev_hashes = checkpoints[0][1]
    for module_id, hashes in checkpoints[1:]:
        if hashes != prev_hashes:
            return module_id
        prev_hashes = hashes
    return None


def process_file(
    input_path: str | Path,
    enabled_modules: set[str],
    output_dir: str | Path | None = None,
) -> ProcessingReport:
    input_path = Path(input_path)
    output_dir = Path(output_dir) if output_dir else input_path.parent
    output_path = output_dir / f"{input_path.stem}{CLEANED_SUFFIX}.xlsx"
    log_path = output_dir / f"{input_path.stem}{LOG_SUFFIX}.txt"

    original_size = input_path.stat().st_size

    try:
        original = OpcPackage(input_path)
        working = OpcPackage(input_path)
    except Exception as exc:  # 손상된 zip/파일 등
        report = ProcessingReport(
            input_path=str(input_path),
            output_path=None,
            original_size=original_size,
            cleaned_size=None,
            error=f"파일을 열 수 없습니다: {exc}",
        )
        _write_log(log_path, report)
        return report

    registry = build_module_registry()
    module_results = []
    checkpoints = [("__baseline__", _checkpoint_hash(working))]

    for module_id in FIXED_ORDER:
        if module_id not in enabled_modules:
            continue
        module = registry[module_id]
        result = module.run(working)
        module_results.append(result)
        checkpoints.append((module_id, _checkpoint_hash(working)))

    verification = verify_package(original, working)
    if verification.passed:
        sanity_error = _openpyxl_sanity_check(working)
        if sanity_error:
            verification.passed = False
            verification.mismatches.append(
                f"openpyxl로 결과 파일을 열 수 없습니다 (구조적 손상 의심): {sanity_error}"
            )
    culprit = None if verification.passed else _find_culprit(checkpoints)

    report = ProcessingReport(
        input_path=str(input_path),
        output_path=str(output_path) if verification.passed else None,
        original_size=original_size,
        cleaned_size=None,
        module_results=module_results,
        verification=verification,
        checkpoint_culprit=culprit,
    )

    if verification.passed:
        working.save(output_path)
        report.cleaned_size = output_path.stat().st_size

    _write_log(log_path, report)
    return report


def _write_log(log_path: Path, report: ProcessingReport) -> None:
    from xlcompact.pipeline.report import render_text_log

    log_path.parent.mkdir(parents=True, exist_ok=True)
    log_path.write_text(render_text_log(report), encoding="utf-8")

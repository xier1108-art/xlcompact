"""정리 모듈을 고정된 순서로 실행하고, 결과를 임시 파일로 저장한 뒤 그 파일을
'다시 열어서' 원본과 대조해 통과해야만 결과 파일로 확정한다. 이 파일이
"원본은 절대 건드리지 않는다"는 약속을 실제로 지키는 곳이다.

검증은 메모리 안의 트리가 아니라 디스크에 실제로 쓰인 파일을 대상으로 한다 —
저장 과정에서 무언가 어긋나도 잡아낼 수 있게. 어느 모듈이 문제였는지 찾는
모듈별 체크포인트는 비싸서(수백만 셀 파일에서 한 번에 십수 초) 검증이
실패했을 때만 처음부터 다시 돌려서 찾는다. 실패는 드물기 때문에 정상 경로의
처리 시간을 몇 배 줄여준다."""
from __future__ import annotations

import io
import os
import tempfile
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
from xlcompact.modules.m8_calc_chain import CalcChainModule
from xlcompact.pipeline.report import ProcessingReport
from xlcompact.verify.verifier import VerificationResult, verify_package
from xlcompact.xmlio.fsutil import retry_on_lock
from xlcompact.xmlio.package import OpcPackage

# M3가 먼저 죽은 이름정의를 지워야 M7이 "이제 아무도 참조 안 하는 외부링크"를
# 더 많이 찾아낼 수 있다. 관계 그래프를 건드리는 M5는 그 다음에, 이미지는
# 가장 느린 작업이라 마지막에.
FIXED_ORDER = ["M3", "M7", "M5", "M2", "M4", "M6", "M8", "M1"]

_MODULE_CLASSES: dict[str, type[CleanupModule]] = {
    "M1": ImageRecompressModule,
    "M2": UsedRangeTrimModule,
    "M3": OrphanNamesModule,
    "M4": ConditionalFormatMergeModule,
    "M5": EmptyShapeRemovalModule,
    "M6": PivotCacheModule,
    "M7": ExternalLinkCacheModule,
    "M8": CalcChainModule,
}


def build_module_registry() -> dict[str, CleanupModule]:
    return {mid: cls() for mid, cls in _MODULE_CLASSES.items()}


def _openpyxl_sanity_check(source) -> str | None:
    """openpyxl(우리와 완전히 독립된 별도 파서)로 결과를 열어봐서 구조적으로
    말이 되는지 이중 확인한다. 우리 자체 해시 검증은 셀 값·수식만 보므로,
    실제로 겪었던 사고(외부링크의 sheetDataSet을 완전히 비웠더니 스키마상
    빈 시퀀스를 허용하지 않는 파서가 있어 Excel이 복구 모드로 열면서 서식을
    통째로 날려버린 일)처럼 값 해시는 통과하지만 구조 자체가 깨진 경우를
    이 검사 없이는 잡아낼 수 없다. source는 파일 경로나 파일 객체.
    실패 시 사유 문자열, 성공 시 None."""
    try:
        import openpyxl
    except ImportError:
        return None
    try:
        if isinstance(source, (str, Path)):
            # 경로로 주면 openpyxl이 확장자(.xlsx.tmp)를 보고 거부하므로 파일 객체로 넘긴다
            with retry_on_lock(open, source, "rb") as fh:
                openpyxl.load_workbook(fh, read_only=True, data_only=False).close()
        else:
            openpyxl.load_workbook(source, read_only=True, data_only=False).close()
        return None
    except Exception as exc:
        return f"{type(exc).__name__}: {exc}"


def _zip_in_memory(package: OpcPackage) -> io.BytesIO:
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        for name in package.list_parts():
            zf.writestr(name, package.current_bytes(name))
    buf.seek(0)
    return buf


def _find_culprit(input_path: Path, enabled_modules: set[str]) -> str | None:
    """검증이 실패했을 때만 부른다. 처음부터 다시 돌리면서 모듈 하나 끝날 때마다
    원본과 대조해, 처음으로 어긋나게 만든 모듈을 찾는다."""
    original = OpcPackage(input_path)
    working = OpcPackage(input_path)
    registry = build_module_registry()
    for module_id in FIXED_ORDER:
        if module_id not in enabled_modules:
            continue
        registry[module_id].run(working)
        if not verify_package(original, working).passed:
            return module_id
        if _openpyxl_sanity_check(_zip_in_memory(working)):
            return module_id
    return None


def process_file(
    input_path: str | Path,
    enabled_modules: set[str],
    output_dir: str | Path | None = None,
    progress=None,
) -> ProcessingReport:
    """progress(단계설명: str)를 주면 단계가 바뀔 때마다 부른다(GUI 진행 표시용)."""
    input_path = Path(input_path)
    output_dir = Path(output_dir) if output_dir else input_path.parent
    output_path = output_dir / f"{input_path.stem}{CLEANED_SUFFIX}.xlsx"
    log_path = output_dir / f"{input_path.stem}{LOG_SUFFIX}.txt"
    report_progress = progress or (lambda _msg: None)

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
            log_path=str(log_path),
        )
        _write_log(log_path, report)
        return report

    registry = build_module_registry()
    module_results = []
    for module_id in FIXED_ORDER:
        if module_id not in enabled_modules:
            continue
        report_progress(f"{module_id} {registry[module_id].label}")
        module_results.append(registry[module_id].run(working))

    report_progress("저장 및 검증")
    output_dir.mkdir(parents=True, exist_ok=True)
    fd, tmp_name = tempfile.mkstemp(suffix=".xlsx.tmp", dir=str(output_dir))
    os.close(fd)
    tmp_path = Path(tmp_name)
    try:
        working.save(tmp_path)
        del working  # 큰 파일에서 메모리에 트리가 두 벌 이상 쌓이지 않도록
        verification = verify_package(original, OpcPackage(tmp_path))
        if verification.passed:
            sanity_error = _openpyxl_sanity_check(tmp_path)
            if sanity_error:
                verification.passed = False
                verification.mismatches.append(
                    f"openpyxl로 결과 파일을 열 수 없습니다 (구조적 손상 의심): {sanity_error}"
                )
        if verification.passed:
            retry_on_lock(os.replace, tmp_path, output_path)
    except Exception as exc:
        verification = VerificationResult(passed=False, mismatches=[f"검증 중 오류: {exc}"])
    finally:
        if tmp_path.exists():
            try:
                retry_on_lock(tmp_path.unlink)
            except OSError:
                pass  # 임시 파일 정리 실패가 결과 판정을 뒤집으면 안 된다

    culprit = None
    if not verification.passed:
        report_progress("문제 모듈 찾는 중")
        try:
            culprit = _find_culprit(input_path, enabled_modules)
        except Exception:
            culprit = None

    report = ProcessingReport(
        input_path=str(input_path),
        output_path=str(output_path) if verification.passed else None,
        original_size=original_size,
        cleaned_size=output_path.stat().st_size if verification.passed else None,
        module_results=module_results,
        verification=verification,
        checkpoint_culprit=culprit,
        log_path=str(log_path),
    )
    _write_log(log_path, report)
    return report


def _write_log(log_path: Path, report: ProcessingReport) -> None:
    from xlcompact.pipeline.report import render_text_log

    log_path.parent.mkdir(parents=True, exist_ok=True)
    log_path.write_text(render_text_log(report), encoding="utf-8")

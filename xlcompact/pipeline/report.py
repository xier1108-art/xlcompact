"""처리 결과를 사용자가 읽을 수 있는 텍스트 로그와 구조화된 리포트로 정리."""
from __future__ import annotations

import datetime
from dataclasses import dataclass, field

from xlcompact.modules.base import ModuleResult
from xlcompact.verify.verifier import VerificationResult


@dataclass
class ProcessingReport:
    input_path: str
    output_path: str | None
    original_size: int
    cleaned_size: int | None
    module_results: list[ModuleResult] = field(default_factory=list)
    verification: VerificationResult | None = None
    checkpoint_culprit: str | None = None
    error: str | None = None
    log_path: str | None = None

    @property
    def succeeded(self) -> bool:
        return self.error is None and self.verification is not None and self.verification.passed

    @property
    def saved_bytes(self) -> int:
        if self.cleaned_size is None:
            return 0
        return max(0, self.original_size - self.cleaned_size)

    @property
    def saved_ratio(self) -> float:
        if not self.original_size or self.cleaned_size is None:
            return 0.0
        return self.saved_bytes / self.original_size


def render_text_log(report: ProcessingReport) -> str:
    lines: list[str] = []
    lines.append(f"엑셀 압축 처리 로그 — {datetime.datetime.now().isoformat(timespec='seconds')}")
    lines.append(f"원본 파일: {report.input_path}")
    lines.append(f"원본 크기: {report.original_size:,} bytes")
    lines.append("")

    if report.error:
        lines.append(f"오류로 처리 중단: {report.error}")
        return "\n".join(lines)

    lines.append("적용 모듈:")
    if not report.module_results:
        lines.append("  (선택된 모듈 없음)")
    for result in report.module_results:
        status = "변경됨" if result.changed else "변경 없음"
        lines.append(f"[{result.module_id}] {status}")
        for log_line in result.log_lines:
            lines.append(log_line)
    lines.append("")

    if report.verification is None:
        lines.append("검증이 수행되지 않았습니다.")
        return "\n".join(lines)

    if report.verification.passed:
        lines.append("검증: 통과 — 모든 셀 값·수식·이미지가 처리 전후 동일함을 확인했습니다.")
        lines.append(f"결과 파일: {report.output_path}")
        lines.append(f"결과 크기: {report.cleaned_size:,} bytes")
        lines.append(
            f"절감: {report.saved_bytes:,} bytes ({report.saved_ratio * 100:.1f}%)"
        )
    else:
        lines.append("검증: 실패 — 결과 파일을 생성하지 않고 원본을 그대로 유지합니다.")
        if report.checkpoint_culprit:
            lines.append(f"의심되는 모듈: {report.checkpoint_culprit}")
        for mismatch in report.verification.mismatches:
            lines.append(f"  - {mismatch}")

    return "\n".join(lines)

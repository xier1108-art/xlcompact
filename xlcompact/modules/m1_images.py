"""M1 — 이미지 재압축.

xl/media/*의 바이너리만 건드린다 — 셀 데이터/수식과는 아무 관계가 없는
영역이라 검증 레이어의 값 해시 비교에 전혀 영향을 주지 않는다(이미지
자체는 앵커 위치로만 대조된다). 포맷은 절대 바꾸지 않는다(PNG->PNG,
JPEG->JPEG) — 포맷을 바꾸면 [Content_Types].xml/관계까지 손대야 해서
위험이 커지는데, 얻는 이득에 비해 그럴 필요가 없다."""
from __future__ import annotations

import io
from pathlib import PurePosixPath

from PIL import Image

from xlcompact.constants import (
    IMAGE_JPEG_QUALITY,
    IMAGE_MAX_LONG_EDGE_PX,
    IMAGE_RASTER_EXTS,
    IMAGE_SMALL_SKIP_BYTES,
    IMAGE_SMALL_SKIP_PX,
    IMAGE_VECTOR_EXTS,
)
from xlcompact.modules.base import CleanupModule, ModuleResult
from xlcompact.xmlio.package import OpcPackage

_FORMAT_BY_EXT = {
    ".png": "PNG",
    ".jpg": "JPEG",
    ".jpeg": "JPEG",
    ".gif": "GIF",
    ".bmp": "BMP",
    ".tiff": "TIFF",
}


class ImageRecompressModule(CleanupModule):
    module_id = "M1"
    label = "이미지 재압축"

    def run(self, package: OpcPackage) -> ModuleResult:
        media_parts = package.list_parts(prefix="xl/media/")
        if not media_parts:
            return ModuleResult(self.module_id, changed=False, stats={"images_processed": 0})

        processed = 0
        skipped_small = 0
        skipped_vector = 0
        skipped_unsupported = 0
        skipped_no_gain = 0
        bytes_before_total = 0
        bytes_after_total = 0
        log_lines: list[str] = []

        for part in media_parts:
            ext = PurePosixPath(part).suffix.lower()
            data = package.get_bytes(part)

            if ext in IMAGE_VECTOR_EXTS:
                skipped_vector += 1
                continue
            if ext not in IMAGE_RASTER_EXTS or ext not in _FORMAT_BY_EXT:
                skipped_unsupported += 1
                continue
            if len(data) < IMAGE_SMALL_SKIP_BYTES:
                skipped_small += 1
                continue

            try:
                img = Image.open(io.BytesIO(data))
                img.load()
            except Exception:
                skipped_unsupported += 1
                continue

            if ext == ".gif" and getattr(img, "is_animated", False):
                # 애니메이션 GIF를 다시 저장하면 프레임이 소실될 수 있어 건드리지 않는다.
                skipped_unsupported += 1
                continue

            width, height = img.size
            if max(width, height) <= IMAGE_SMALL_SKIP_PX:
                skipped_small += 1
                continue

            target_format = _FORMAT_BY_EXT[ext]
            resized = img
            if max(width, height) > IMAGE_MAX_LONG_EDGE_PX:
                scale = IMAGE_MAX_LONG_EDGE_PX / max(width, height)
                new_size = (max(1, round(width * scale)), max(1, round(height * scale)))
                resized = img.resize(new_size, Image.LANCZOS)

            out_buf = io.BytesIO()
            try:
                if target_format == "JPEG":
                    if resized.mode not in ("RGB", "L"):
                        resized = resized.convert("RGB")
                    resized.save(out_buf, format="JPEG", quality=IMAGE_JPEG_QUALITY, optimize=True)
                elif target_format == "PNG":
                    resized.save(out_buf, format="PNG", optimize=True)
                else:
                    resized.save(out_buf, format=target_format)
            except Exception:
                skipped_unsupported += 1
                continue

            new_bytes = out_buf.getvalue()
            if len(new_bytes) < len(data):
                package.put_bytes(part, new_bytes)
                processed += 1
                bytes_before_total += len(data)
                bytes_after_total += len(new_bytes)
                log_lines.append(f"  - {part}: {len(data):,} -> {len(new_bytes):,} bytes")
            else:
                skipped_no_gain += 1

        stats = {
            "images_processed": processed,
            "images_skipped_small": skipped_small,
            "images_skipped_vector": skipped_vector,
            "images_skipped_unsupported": skipped_unsupported,
            "images_skipped_no_gain": skipped_no_gain,
            "bytes_before": bytes_before_total,
            "bytes_after": bytes_after_total,
        }
        if processed == 0:
            return ModuleResult(self.module_id, changed=False, stats=stats)

        log_lines.insert(
            0,
            f"M1 이미지 재압축: {processed}개 처리, "
            f"{bytes_before_total:,} -> {bytes_after_total:,} bytes",
        )
        return ModuleResult(self.module_id, changed=True, stats=stats, log_lines=log_lines)

"""M1 — 이미지 재압축.

xl/media/*의 그림만 다룬다 — 셀 데이터/수식과는 관계없는 영역이라 검증
레이어의 값 해시에 영향을 주지 않는다(그림은 앵커 위치로만 대조된다).

두 가지로 줄인다.

1. **셀에 실제로 보이는 크기에 맞춰 축소** — 엑셀의 '그림 압축'과 같은 방식.
   3cm 칸에 들어간 증명사진이 2000px로 저장돼 있는 식의 낭비가 실사용
   파일에서 가장 흔했다. 드로잉의 표시 크기(EMU)와 자르기(srcRect)를 읽어
   IMAGE_TARGET_PPI 기준으로 필요한 픽셀만 남긴다. 메모(댓글)에 넣은 사진처럼
   VML 도형에 들어간 그림도 상자 크기를 읽어 같은 기준을 적용한다. 표시 크기를
   확실히 알 수 없는 그림(차트 배경, 도형 채우기, 그룹 안의 그림 등)은 예전처럼
   긴 변 상한(IMAGE_MAX_LONG_EDGE_PX)만 적용한다.
2. **사진인 PNG/BMP/TIFF는 JPEG로 변환** — 사진을 PNG로 붙여넣으면 JPEG보다
   5~10배 크다. 투명 배경이 있거나, 색 수가 적어 스크린샷·도표로 보이거나,
   JPEG로 바꿔도 이득이 크지 않으면 변환하지 않는다. 변환하면 파트 이름의
   확장자가 바뀌므로 그 그림을 가리키는 모든 .rels와 [Content_Types].xml을
   함께 고친다.

어떤 경우든 결과가 원본보다 크면 원본을 그대로 둔다."""
from __future__ import annotations

import io
import math
import re
from dataclasses import dataclass
from pathlib import PurePosixPath

from PIL import Image

from xlcompact.constants import (
    EMU_PER_INCH,
    IMAGE_JPEG_MAX_RATIO,
    IMAGE_JPEG_QUALITY,
    IMAGE_MAX_LONG_EDGE_PX,
    IMAGE_PHOTO_MIN_COLORS,
    IMAGE_RASTER_EXTS,
    IMAGE_SMALL_SKIP_BYTES,
    IMAGE_SMALL_SKIP_PX,
    IMAGE_TARGET_PPI,
    IMAGE_VECTOR_EXTS,
    NS,
    qn,
)
from xlcompact.modules.base import CleanupModule, ModuleResult
from xlcompact.xmlio.package import OpcPackage
from xlcompact.xmlio.relationships import (
    ensure_default_content_type,
    owner_of_rels,
    relative_target,
    remove_content_type_override,
    resolve_relative_target,
)

_FORMAT_BY_EXT = {
    ".png": "PNG",
    ".jpg": "JPEG",
    ".jpeg": "JPEG",
    ".gif": "GIF",
    ".bmp": "BMP",
    ".tif": "TIFF",
    ".tiff": "TIFF",
}
# 손실 없는 포맷이라 사진이면 JPEG로, 아니면 PNG로 바꿀 수 있는 원본들
_CONVERTIBLE = {".png", ".bmp", ".tif", ".tiff"}
_R_EMBED = f"{{{NS['r']}}}embed"
_R_LINK = f"{{{NS['r']}}}link"
_MIN_TARGET_PX = 64
_EXIF_ORIENTATION = 0x0112


@dataclass
class _MediaRef:
    rels_path: str
    owner: str
    rid: str


def _collect_media_refs(package: OpcPackage) -> dict[str, list[_MediaRef]]:
    """패키지 안의 모든 .rels를 훑어, 각 미디어 파트를 누가 가리키는지 모은다."""
    refs: dict[str, list[_MediaRef]] = {}
    for rels_path in package.list_parts():
        if not rels_path.endswith(".rels"):
            continue
        owner = owner_of_rels(rels_path)
        root = package.get_xml(rels_path)
        for rel in root.findall(f"{{{NS['pkgrel']}}}Relationship"):
            if rel.get("TargetMode") == "External":
                continue
            target = rel.get("Target")
            if not target:
                continue
            part = resolve_relative_target(owner, target)
            if part.startswith("xl/media/"):
                refs.setdefault(part, []).append(_MediaRef(rels_path, owner, rel.get("Id")))
    return refs


def _measure_in_drawing(package: OpcPackage, drawing_part: str, rid: str) -> tuple[float, float] | None:
    """드로잉 안에서 rid를 쓰는 모든 그림의 '원본 픽셀이 필요한 크기'(EMU,
    자르기 보정 포함)의 최댓값. 하나라도 확실히 잴 수 없으면 None."""
    if not (drawing_part.startswith("xl/drawings/") and drawing_part.endswith(".xml")):
        return None
    root = package.get_xml(drawing_part)
    best_w = best_h = 0.0
    found = False
    for blip in root.iter(qn("a:blip")):
        if blip.get(_R_EMBED) != rid and blip.get(_R_LINK) != rid:
            continue
        pic = next(blip.iterancestors(qn("xdr:pic")), None)
        if pic is None:
            return None  # 도형 그림 채우기 등 — 표시 크기를 알 수 없음
        if next(pic.iterancestors(qn("xdr:grpSp")), None) is not None:
            return None  # 그룹 안이면 좌표계가 그룹 변환에 묶여 있음
        # 엑셀은 그림 자체의 xfrm에, 일부 프로그램(openpyxl 등)은 앵커에 크기를 적는다.
        # twoCellAnchor인데 xfrm이 없으면 열 너비를 알아야 해서 잴 수 없다.
        ext = pic.find(f"{qn('xdr:spPr')}/{qn('a:xfrm')}/{qn('a:ext')}")
        if ext is None:
            anchor = pic.getparent()
            if anchor is not None and anchor.tag in (qn("xdr:oneCellAnchor"), qn("xdr:absoluteAnchor")):
                ext = anchor.find(qn("xdr:ext"))
        if ext is None:
            return None
        try:
            cx = int(ext.get("cx", "0"))
            cy = int(ext.get("cy", "0"))
        except ValueError:
            return None
        if cx <= 0 or cy <= 0:
            return None
        frac_w = frac_h = 1.0
        src_rect = pic.find(f"{qn('xdr:blipFill')}/{qn('a:srcRect')}")
        if src_rect is not None:
            def _pct(attr: str) -> float:
                try:
                    return int(src_rect.get(attr, "0")) / 100000
                except ValueError:
                    return 0.0
            # 일부만 잘라서 보여주면 보이는 부분이 원본의 일부이므로 더 많은
            # 픽셀이 필요하다. 음수(여백)는 보수적으로 1로 둔다.
            frac_w = min(1.0, max(0.05, 1 - _pct("l") - _pct("r")))
            frac_h = min(1.0, max(0.05, 1 - _pct("t") - _pct("b")))
        best_w = max(best_w, cx / frac_w)
        best_h = max(best_h, cy / frac_h)
        found = True
    return (best_w, best_h) if found else None


_VML_SHAPE_RE = re.compile(r"<v:shape\b.*?</v:shape>", re.S)
_VML_OPEN_TAG_RE = re.compile(r"<v:shape\b[^>]*>", re.S)
_VML_STYLE_RE = re.compile(r"""\bstyle\s*=\s*(['"])(.*?)\1""", re.S)
_VML_PIC_TAG_RE = re.compile(r"<v:(fill|imagedata)\b[^>]*>", re.S)
_CSS_LEN_RE = re.compile(r"^\s*([\d.]+)\s*(pt|px|in|cm|mm)?\s*$")
_EMU_PER_UNIT = {"pt": 12700, "px": 9525, "in": 914400, "cm": 360000, "mm": 36000, None: 9525}


def _css_length_emu(style: str, prop: str) -> float | None:
    for decl in style.split(";"):
        key, _, value = decl.partition(":")
        if key.strip().lower() == prop:
            m = _CSS_LEN_RE.match(value)
            if not m:
                return None
            return float(m.group(1)) * _EMU_PER_UNIT[m.group(2)]
    return None


def _measure_in_vml(package: OpcPackage, vml_part: str, rid: str) -> tuple[float, float] | None:
    """메모(댓글)에 넣은 사진 등 VML 도형의 그림. 메모 상자 크기에 맞춰
    늘려 보여주는(type="frame") 경우만 잰다. VML은 정식 XML이 아닌 경우가
    많아 정규식으로 읽고, 조금이라도 애매하면 None(=건드리지 않음)."""
    try:
        text = package.get_bytes(vml_part).decode("utf-8", errors="replace")
    except KeyError:
        return None
    relid = re.compile(rf"""\b(?:o:relid|r:id)\s*=\s*(['"]){re.escape(rid)}\1""")
    best_w = best_h = 0.0
    found = False
    for shape in _VML_SHAPE_RE.findall(text):
        uses = [m.group(0) for m in _VML_PIC_TAG_RE.finditer(shape) if relid.search(m.group(0))]
        if not uses:
            continue
        for tag in uses:
            if tag.startswith("<v:fill") and 'type="frame"' not in tag and "type='frame'" not in tag:
                return None  # 바둑판식 등으로 채우면 표시 크기와 픽셀이 대응하지 않는다
            if tag.startswith("<v:imagedata") and re.search(r"\bcrop(?:top|bottom|left|right)\s*=", tag):
                return None
        open_tag = _VML_OPEN_TAG_RE.match(shape)
        style_m = _VML_STYLE_RE.search(open_tag.group(0)) if open_tag else None
        if not style_m:
            return None
        width = _css_length_emu(style_m.group(2), "width")
        height = _css_length_emu(style_m.group(2), "height")
        if not width or not height:
            return None
        best_w = max(best_w, width)
        best_h = max(best_h, height)
        found = True
    return (best_w, best_h) if found else None


def _measure(package: OpcPackage, owner: str, rid: str) -> tuple[float, float] | None:
    if owner.endswith(".vml"):
        return _measure_in_vml(package, owner, rid)
    return _measure_in_drawing(package, owner, rid)


def _required_emu(package: OpcPackage, refs: list[_MediaRef]) -> tuple[float, float] | None:
    best_w = best_h = 0.0
    for ref in refs:
        measured = _measure(package, ref.owner, ref.rid)
        if measured is None:
            return None
        best_w = max(best_w, measured[0])
        best_h = max(best_h, measured[1])
    return (best_w, best_h) if refs else None


def _target_scale(img: Image.Image, required_emu: tuple[float, float] | None) -> float:
    width, height = img.size
    if required_emu is None:
        long_edge = max(width, height)
        return min(1.0, IMAGE_MAX_LONG_EDGE_PX / long_edge)
    need_w = max(_MIN_TARGET_PX, math.ceil(required_emu[0] / EMU_PER_INCH * IMAGE_TARGET_PPI))
    need_h = max(_MIN_TARGET_PX, math.ceil(required_emu[1] / EMU_PER_INCH * IMAGE_TARGET_PPI))
    # 늘려서 표시된 그림(가로세로비가 다름)도 양쪽 다 충분하도록 큰 쪽 비율을 쓴다
    scale = max(need_w / width, need_h / height)
    return min(1.0, scale)


def _has_transparency(img: Image.Image) -> bool:
    if img.mode in ("RGBA", "LA", "PA"):
        return img.getchannel("A").getextrema()[0] < 255
    return img.mode == "P" and "transparency" in img.info


def _looks_like_photo(img: Image.Image) -> bool:
    thumb = img.convert("RGB")
    thumb = thumb.resize(
        (min(256, thumb.width), min(256, thumb.height)), Image.Resampling.NEAREST
    )
    colors = thumb.getcolors(maxcolors=IMAGE_PHOTO_MIN_COLORS)
    return colors is None  # 색이 임계값보다 많으면 getcolors가 None을 돌려준다


def _encode(img: Image.Image, fmt: str, source_info: dict) -> bytes:
    buf = io.BytesIO()
    extra = {}
    if source_info.get("icc_profile"):
        extra["icc_profile"] = source_info["icc_profile"]
    if fmt == "JPEG":
        if img.mode not in ("RGB", "L"):
            img = img.convert("RGB")
        orientation = source_info.get("orientation")
        if orientation and orientation != 1:
            # 회전 정보(Orientation)만 남긴다. 잃으면 사진이 눕혀져 보일 수 있고,
            # 나머지 EXIF(카메라 미리보기 썸네일, GPS 위치 등)는 장당 수십KB씩
            # 차지하는 데다 현장 사진의 위치정보까지 그대로 퍼뜨리게 된다.
            exif = Image.Exif()
            exif[_EXIF_ORIENTATION] = orientation
            extra["exif"] = exif.tobytes()
        img.save(buf, format="JPEG", quality=IMAGE_JPEG_QUALITY, optimize=True, **extra)
    elif fmt == "PNG":
        img.save(buf, format="PNG", optimize=True, **extra)
    else:
        img.save(buf, format=fmt)
    return buf.getvalue()


def _rename_media(
    package: OpcPackage, old_part: str, refs: list[_MediaRef], new_ext: str, data: bytes
) -> str:
    base = old_part.rsplit(".", 1)[0]
    new_part = f"{base}.{new_ext}"
    suffix = 1
    while package.has_part(new_part):
        new_part = f"{base}_{suffix}.{new_ext}"
        suffix += 1

    package.put_bytes(new_part, data)
    for ref in refs:
        rels_root = package.get_xml(ref.rels_path)
        for rel in rels_root.findall(f"{{{NS['pkgrel']}}}Relationship"):
            if rel.get("Id") != ref.rid:
                continue
            old_target = rel.get("Target") or ""
            if old_target.startswith("/"):
                rel.set("Target", "/" + new_part)
            else:
                rel.set("Target", relative_target(ref.owner, new_part))
        package.mark_dirty(ref.rels_path)
    package.remove_part(old_part)
    remove_content_type_override(package, old_part)
    content_type = "image/jpeg" if new_ext == "jpeg" else f"image/{new_ext}"
    ensure_default_content_type(package, new_ext, content_type)
    return new_part


class ImageRecompressModule(CleanupModule):
    module_id = "M1"
    label = "이미지 재압축"

    def run(self, package: OpcPackage) -> ModuleResult:
        media_parts = package.list_parts(prefix="xl/media/")
        if not media_parts:
            return ModuleResult(self.module_id, changed=False, stats={"images_processed": 0})

        all_refs = _collect_media_refs(package)

        processed = 0
        converted = 0
        resized_by_display = 0
        skipped = 0
        bytes_before_total = 0
        bytes_after_total = 0
        log_lines: list[str] = []

        for part in media_parts:
            ext = PurePosixPath(part).suffix.lower()
            data = package.get_bytes(part)
            refs = all_refs.get(part, [])

            if ext in IMAGE_VECTOR_EXTS or ext not in IMAGE_RASTER_EXTS or ext not in _FORMAT_BY_EXT:
                skipped += 1
                continue
            if len(data) < IMAGE_SMALL_SKIP_BYTES or not refs:
                skipped += 1
                continue
            try:
                img = Image.open(io.BytesIO(data))
                img.load()
            except Exception:
                skipped += 1
                continue
            if getattr(img, "is_animated", False) or img.mode in ("CMYK", "I;16", "I", "F"):
                skipped += 1  # 애니메이션 GIF·CMYK·16비트는 다시 저장하면 망가질 수 있다
                continue
            if max(img.size) <= IMAGE_SMALL_SKIP_PX:
                skipped += 1
                continue

            required = _required_emu(package, refs)
            scale = _target_scale(img, required)
            work = img
            did_resize = scale < 0.9
            if did_resize:
                if work.mode == "P":
                    work = work.convert("RGBA" if _has_transparency(img) else "RGB")
                new_size = (max(1, round(img.width * scale)), max(1, round(img.height * scale)))
                work = work.resize(new_size, Image.Resampling.LANCZOS)

            source_fmt = _FORMAT_BY_EXT[ext]
            info = {
                "icc_profile": img.info.get("icc_profile"),
                "orientation": img.getexif().get(_EXIF_ORIENTATION),
            }
            try:
                if source_fmt == "JPEG":
                    candidate, new_ext = _encode(work, "JPEG", info), None
                elif ext in _CONVERTIBLE:
                    png_bytes = _encode(work, "PNG", info)
                    candidate, new_ext = png_bytes, ("png" if ext != ".png" else None)
                    if not _has_transparency(img) and _looks_like_photo(work):
                        jpeg_bytes = _encode(work, "JPEG", info)
                        if len(jpeg_bytes) < IMAGE_JPEG_MAX_RATIO * min(len(png_bytes), len(data)):
                            candidate, new_ext = jpeg_bytes, "jpeg"
                else:  # 정적 GIF 등은 포맷 그대로
                    if not did_resize:
                        skipped += 1
                        continue
                    candidate, new_ext = _encode(work, source_fmt, info), None
            except Exception:
                skipped += 1
                continue

            if len(candidate) >= len(data):
                skipped += 1
                continue

            if new_ext:
                final_part = _rename_media(package, part, refs, new_ext, candidate)
                converted += 1
            else:
                package.put_bytes(part, candidate)
                final_part = part
            processed += 1
            if did_resize and required is not None:
                resized_by_display += 1
            bytes_before_total += len(data)
            bytes_after_total += len(candidate)

            notes = []
            if did_resize:
                notes.append(f"{img.width}x{img.height}->{work.width}x{work.height}")
            if final_part != part:
                notes.append(f"{PurePosixPath(final_part).name}로 변환")
            note = f" ({', '.join(notes)})" if notes else ""
            log_lines.append(f"  - {part}: {len(data):,} -> {len(candidate):,} bytes{note}")

        stats = {
            "images_processed": processed,
            "images_converted": converted,
            "images_resized_to_display": resized_by_display,
            "images_skipped": skipped,
            "bytes_before": bytes_before_total,
            "bytes_after": bytes_after_total,
        }
        if processed == 0:
            return ModuleResult(self.module_id, changed=False, stats=stats)

        log_lines.insert(
            0,
            f"M1 이미지 재압축: {processed}개 처리 (보이는 크기에 맞춰 축소 {resized_by_display}개, "
            f"JPEG 등으로 변환 {converted}개), {bytes_before_total:,} -> {bytes_after_total:,} bytes",
        )
        return ModuleResult(self.module_id, changed=True, stats=stats, log_lines=log_lines)

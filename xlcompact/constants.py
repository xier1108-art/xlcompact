"""OOXML 네임스페이스 및 정리 모듈에서 쓰는 임계값 상수."""

NS = {
    "main": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "ct": "http://schemas.openxmlformats.org/package/2006/content-types",
    "pkgrel": "http://schemas.openxmlformats.org/package/2006/relationships",
    "xdr": "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
}


def qn(prefix_tag: str) -> str:
    """'main:dimension' 같은 'prefix:tag' 문자열을 lxml Clark 표기 '{uri}tag'로 변환."""
    prefix, tag = prefix_tag.split(":", 1)
    return f"{{{NS[prefix]}}}{tag}"


# M1 이미지 재압축
IMAGE_SMALL_SKIP_PX = 400  # 이 크기 이하 이미지는 아이콘/로고로 간주해 건드리지 않음
IMAGE_SMALL_SKIP_BYTES = 50 * 1024  # 50KB 미만은 재압축 효과가 미미해 스킵
IMAGE_MAX_LONG_EDGE_PX = 1600
IMAGE_JPEG_QUALITY = 80
IMAGE_RASTER_EXTS = {".png", ".jpg", ".jpeg", ".gif", ".bmp", ".tiff"}
IMAGE_VECTOR_EXTS = {".emf", ".wmf", ".svg"}

# M5 빈 도형 제거 — EMU(English Metric Unit) 기준, 914400 EMU = 1인치
SHAPE_TINY_EXTENT_EMU = 1000

# 처리 결과물 접미사
CLEANED_SUFFIX = "_cleaned"
LOG_SUFFIX = "_cleaned_log"

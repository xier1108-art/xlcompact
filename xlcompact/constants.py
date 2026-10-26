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
# 셀에 실제로 보이는 크기를 알 수 없을 때만 쓰는 상한
IMAGE_MAX_LONG_EDGE_PX = 1600
# 보이는 크기를 알면 그 크기 기준 이 해상도로 맞춘다 (엑셀 '그림 압축'의 인쇄용 기준과 같음)
IMAGE_TARGET_PPI = 220
IMAGE_JPEG_QUALITY = 80
# 썸네일(256px, 최근접 축소)의 고유 색 수가 이보다 많으면 사진으로 본다.
# 글씨·도표가 있는 스크린샷은 대개 수백~수천 색이라 JPEG로 바꾸면 글자가 뭉개진다.
IMAGE_PHOTO_MIN_COLORS = 6000
# PNG->JPEG 변환은 JPEG 결과가 (최적화한) PNG의 이 비율 미만일 때만 한다.
# 사진이면 보통 5~10배 차이가 나므로, 이득이 애매하면 손실 압축을 하지 않는다.
IMAGE_JPEG_MAX_RATIO = 0.5
EMU_PER_INCH = 914400
IMAGE_RASTER_EXTS = {".png", ".jpg", ".jpeg", ".gif", ".bmp", ".tif", ".tiff"}
IMAGE_VECTOR_EXTS = {".emf", ".wmf", ".svg"}

# M5 빈 도형 제거 — EMU(English Metric Unit) 기준, 914400 EMU = 1인치
SHAPE_TINY_EXTENT_EMU = 1000

# 처리 결과물 접미사
CLEANED_SUFFIX = "_cleaned"
LOG_SUFFIX = "_cleaned_log"

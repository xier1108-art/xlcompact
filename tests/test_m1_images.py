import io
import zipfile
from pathlib import Path

import openpyxl
import pytest
from openpyxl.drawing.image import Image as XLImage
from PIL import Image, ImageDraw

from xlcompact.constants import NS
from xlcompact.modules.m1_images import ImageRecompressModule
from xlcompact.verify.verifier import verify_package
from xlcompact.xmlio.package import OpcPackage

SAMPLES = Path(__file__).parent / "fixtures" / "samples"


def _require_sample(name: str) -> Path:
    p = SAMPLES / name
    if not p.exists():
        pytest.skip(f"sample not generated: {name}")
    return p


def _photo(size, mode="RGB") -> Image.Image:
    """색이 수만 가지인 사진 같은 이미지 (노이즈)."""
    img = Image.merge("RGB", [Image.effect_noise(size, 60) for _ in range(3)])
    if mode == "RGBA":
        alpha = Image.new("L", size, 255)
        ImageDraw.Draw(alpha).ellipse((0, 0, size[0] // 2, size[1] // 2), fill=0)
        img.putalpha(alpha)
    return img


def _screenshot(size) -> Image.Image:
    """글씨·선 위주라 색이 몇 가지뿐인 스크린샷 같은 이미지."""
    img = Image.new("RGB", size, "white")
    draw = ImageDraw.Draw(img)
    for y in range(0, size[1], 40):
        draw.line((0, y, size[0], y), fill="black", width=2)
        draw.text((10, y + 10), "설계변경 내역 1,234,567원" * 3, fill="black")
    return img


def _workbook_with_png(tmp_path: Path, img: Image.Image, display=(150, 100)) -> Path:
    buf = io.BytesIO()
    img.save(buf, format="PNG")
    buf.seek(0)
    wb = openpyxl.Workbook()
    ws = wb.active
    ws["A1"] = "사진"
    xl_img = XLImage(buf)
    xl_img.width, xl_img.height = display
    ws.add_image(xl_img, "B2")
    path = tmp_path / "img.xlsx"
    wb.save(path)
    return path


def _media_parts(pkg: OpcPackage) -> list[str]:
    return pkg.list_parts(prefix="xl/media/")


def _saved_and_reopened(pkg: OpcPackage, tmp_path: Path) -> Path:
    out = tmp_path / "out.xlsx"
    pkg.save(out)
    openpyxl.load_workbook(out)  # 구조가 깨졌으면 여기서 예외
    return out


def test_recompresses_large_photo():
    path = _require_sample("image_bloat.xlsx")
    before = OpcPackage(path)
    after = OpcPackage(path)

    result = ImageRecompressModule().run(after)

    assert result.changed
    assert result.stats["images_processed"] >= 1
    assert result.stats["bytes_after"] < result.stats["bytes_before"]
    assert verify_package(before, after).passed


def test_photo_png_shown_small_is_downscaled_and_converted_to_jpeg(tmp_path):
    path = _workbook_with_png(tmp_path, _photo((2000, 1333)), display=(150, 100))
    before = OpcPackage(path)
    after = OpcPackage(path)

    result = ImageRecompressModule().run(after)

    assert result.stats["images_converted"] == 1
    assert result.stats["images_resized_to_display"] == 1
    media = _media_parts(after)
    assert len(media) == 1 and media[0].endswith(".jpeg")

    # 150x100px(96dpi) 표시 = 약 1.56x1.04인치 -> 220ppi면 약 344x230px
    out_img = Image.open(io.BytesIO(after.get_bytes(media[0])))
    assert out_img.format == "JPEG"
    assert max(out_img.size) <= 400

    rels = after.get_xml("xl/drawings/_rels/drawing1.xml.rels")
    targets = [r.get("Target") for r in rels.findall(f"{{{NS['pkgrel']}}}Relationship")]
    assert any(t.endswith(".jpeg") for t in targets)
    ct = after.get_xml("[Content_Types].xml")
    assert any(
        (d.get("Extension") or "").lower() == "jpeg" for d in ct.findall(f"{{{NS['ct']}}}Default")
    )

    assert verify_package(before, after).passed
    out = _saved_and_reopened(after, tmp_path)
    with zipfile.ZipFile(out) as zf:
        assert not any(n.endswith(".png") for n in zf.namelist() if n.startswith("xl/media/"))


def test_screenshot_png_stays_png_but_is_downscaled(tmp_path):
    path = _workbook_with_png(tmp_path, _screenshot((2400, 1600)), display=(300, 200))
    before = OpcPackage(path)
    after = OpcPackage(path)

    result = ImageRecompressModule().run(after)

    media = _media_parts(after)
    assert len(media) == 1 and media[0].endswith(".png"), "스크린샷은 JPEG로 바꾸면 안 된다"
    assert result.stats["images_converted"] == 0
    out_img = Image.open(io.BytesIO(after.get_bytes(media[0])))
    assert max(out_img.size) < 2400
    assert verify_package(before, after).passed
    _saved_and_reopened(after, tmp_path)


def test_transparent_png_is_never_converted_to_jpeg(tmp_path):
    path = _workbook_with_png(tmp_path, _photo((1600, 1200), mode="RGBA"), display=(150, 100))
    after = OpcPackage(path)

    ImageRecompressModule().run(after)

    media = _media_parts(after)
    assert len(media) == 1 and media[0].endswith(".png"), "투명 배경은 JPEG로 바꾸면 사라진다"


def test_jpeg_keeps_only_orientation_from_exif(tmp_path):
    """회전 정보는 남기고(없으면 사진이 눕혀져 보일 수 있음), 카메라 메타데이터·
    위치정보 같은 나머지는 버린다."""
    exif = Image.Exif()
    exif[0x0112] = 6  # Orientation: 90도 회전
    exif[0x010E] = "촬영 위치 등 메타데이터 " * 200  # ImageDescription
    src = io.BytesIO()
    _photo((2000, 1500)).save(src, format="JPEG", quality=95, exif=exif.tobytes())
    src.seek(0)

    wb = openpyxl.Workbook()
    xl_img = XLImage(src)
    xl_img.width, xl_img.height = 150, 112
    wb.active.add_image(xl_img, "B2")
    path = tmp_path / "exif.xlsx"
    wb.save(path)

    pkg = OpcPackage(path)
    ImageRecompressModule().run(pkg)

    out = Image.open(io.BytesIO(pkg.get_bytes(_media_parts(pkg)[0])))
    out_exif = out.getexif()
    assert out_exif.get(0x0112) == 6
    assert 0x010E not in out_exif


_COMMENT_VML = """<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office">
 <v:shape id="메모_x0020_1" type="#_x0000_t202"
  style='position:absolute;margin-left:10pt;width:99pt;
  height:97.5pt;visibility:hidden'>
  <v:fill o:relid="rId1" o:title="rId1" rotate="t" type="{fill}"/>
  <v:textbox><div style='text-align:left'></div></v:textbox>
 </v:shape>
</xml>"""


def test_measures_comment_picture_box_from_vml(simple_xlsx):
    """메모에 넣은 사진(실사용 파일의 직원 사진 148장이 이 형태였다)의 표시 크기를
    VML 상자 크기에서 읽어야 한다. 정식 XML이 아니어도(<div> 등) 읽혀야 한다."""
    from xlcompact.modules.m1_images import _measure_in_vml

    pkg = OpcPackage(simple_xlsx)
    pkg.put_bytes("xl/drawings/vmlDrawing1.vml", _COMMENT_VML.replace("{fill}", "frame").encode())
    assert _measure_in_vml(pkg, "xl/drawings/vmlDrawing1.vml", "rId1") == (99 * 12700, 97.5 * 12700)
    assert _measure_in_vml(pkg, "xl/drawings/vmlDrawing1.vml", "rId2") is None

    pkg.put_bytes("xl/drawings/vmlDrawing1.vml", _COMMENT_VML.replace("{fill}", "tile").encode())
    assert _measure_in_vml(pkg, "xl/drawings/vmlDrawing1.vml", "rId1") is None, (
        "바둑판식 채우기는 표시 크기와 픽셀이 대응하지 않으므로 재면 안 된다"
    )


def test_noop_on_file_without_images(simple_xlsx):
    before = OpcPackage(simple_xlsx)
    after = OpcPackage(simple_xlsx)
    result = ImageRecompressModule().run(after)
    assert not result.changed
    assert verify_package(before, after).passed

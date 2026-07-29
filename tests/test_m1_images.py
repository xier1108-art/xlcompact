from pathlib import Path

import pytest

from xlcompact.modules.m1_images import ImageRecompressModule
from xlcompact.verify.verifier import verify_package
from xlcompact.xmlio.package import OpcPackage

SAMPLES = Path(__file__).parent / "fixtures" / "samples"


def _require_sample(name: str) -> Path:
    p = SAMPLES / name
    if not p.exists():
        pytest.skip(f"sample not generated: {name}")
    return p


def test_recompresses_large_photo():
    path = _require_sample("image_bloat.xlsx")
    before = OpcPackage(path)
    after = OpcPackage(path)

    media_parts_before = {p: len(after.get_bytes(p)) for p in after.list_parts(prefix="xl/media/")}
    assert media_parts_before, "fixture should contain at least one image"

    result = ImageRecompressModule().run(after)

    assert result.changed
    assert result.stats["images_processed"] >= 1
    assert result.stats["bytes_after"] < result.stats["bytes_before"]

    for part in media_parts_before:
        assert len(after.get_bytes(part)) <= media_parts_before[part]

    verification = verify_package(before, after)
    assert verification.passed, verification.mismatches


def test_noop_on_file_without_images(simple_xlsx):
    before = OpcPackage(simple_xlsx)
    after = OpcPackage(simple_xlsx)
    result = ImageRecompressModule().run(after)
    assert not result.changed
    assert verify_package(before, after).passed

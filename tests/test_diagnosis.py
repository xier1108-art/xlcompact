from pathlib import Path

import pytest

from xlcompact.diagnosis.profile import classify

SAMPLES = Path(__file__).parent / "fixtures" / "samples"


def _require_sample(name: str) -> Path:
    p = SAMPLES / name
    if not p.exists():
        pytest.skip(f"sample not generated: {name} (run make_bloated_samples first)")
    return p


def test_used_range_bloat_detected():
    result = classify(str(_require_sample("used_range_bloat.xlsx")))
    assert result.module("M2").default_on is True


def test_image_bloat_detected():
    result = classify(str(_require_sample("image_bloat.xlsx")))
    assert result.module("M1").default_on is True


def test_orphan_names_detected():
    result = classify(str(_require_sample("orphan_names.xlsx")))
    assert result.module("M3").default_on is True


def test_cf_fragmentation_detected():
    result = classify(str(_require_sample("cf_fragmented.xlsx")))
    assert result.module("M4").default_on is True


def test_pivot_cache_detected():
    result = classify(str(_require_sample("pivot_cache.xlsx")))
    assert result.module("M6").default_on is True


def test_empty_shapes_detected():
    result = classify(str(_require_sample("empty_shapes.xlsx")))
    assert result.module("M5").default_on is True


def test_clean_file_has_no_false_positives():
    # combined.xlsx has real evidence, but a truly minimal file should not
    # trigger any module.
    import openpyxl

    from xlcompact.diagnosis.profile import classify as classify_fn

    path = SAMPLES / "_clean_minimal.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws["A1"] = "hello"
    SAMPLES.mkdir(parents=True, exist_ok=True)
    wb.save(path)

    result = classify_fn(str(path))
    for m in result.modules:
        assert m.default_on is False, f"false positive: {m.module_id} — {m.evidence}"

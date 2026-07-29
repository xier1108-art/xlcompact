from pathlib import Path

import pytest

from xlcompact.modules.m6_pivot_cache import PivotCacheModule
from xlcompact.verify.verifier import verify_package
from xlcompact.xmlio.package import OpcPackage

SAMPLES = Path(__file__).parent / "fixtures" / "samples"


def _require_sample(name: str) -> Path:
    p = SAMPLES / name
    if not p.exists():
        pytest.skip(f"sample not generated: {name}")
    return p


def test_detaches_pivot_cache_and_empties_records():
    path = _require_sample("pivot_cache.xlsx")
    before = OpcPackage(path)
    after = OpcPackage(path)

    records_before_len = len(after.get_bytes("xl/pivotCache/pivotCacheRecords1.xml"))

    result = PivotCacheModule().run(after)

    assert result.changed
    assert result.stats["pivot_caches_detached"] == 1

    def_root = after.get_xml("xl/pivotCache/pivotCacheDefinition1.xml")
    assert def_root.get("refreshOnLoad") == "1"

    records_after_len = len(after.get_bytes("xl/pivotCache/pivotCacheRecords1.xml"))
    assert records_after_len < records_before_len

    verification = verify_package(before, after)
    assert verification.passed, verification.mismatches


def test_noop_on_file_without_pivot_cache(simple_xlsx):
    before = OpcPackage(simple_xlsx)
    after = OpcPackage(simple_xlsx)
    result = PivotCacheModule().run(after)
    assert not result.changed
    assert verify_package(before, after).passed

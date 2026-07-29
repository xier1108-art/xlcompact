import zipfile

import openpyxl
import pytest


@pytest.fixture
def simple_xlsx(tmp_path):
    """차트/서식 없는 아주 단순한 xlsx 하나를 만들어 반환 (플러밍 라운드트립 테스트용)."""
    path = tmp_path / "simple.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    ws["A1"] = "이름"
    ws["B1"] = "값"
    ws["A2"] = "합계"
    ws["B2"] = 42
    ws["B3"] = "=B2*2"
    wb.save(path)
    return path


def read_all_parts(path) -> dict[str, bytes]:
    with zipfile.ZipFile(path) as zf:
        return {name: zf.read(name) for name in zf.namelist()}

import pytest
from openpyxl import Workbook


@pytest.fixture
def make_xlsx(tmp_path):
    """make_xlsx(rows, setup=None, name="t.xlsx") -> path.  rows: list of row lists (None = empty)."""
    def _make(rows, setup=None, name="t.xlsx", title="Sheet1"):
        wb = Workbook()
        ws = wb.active
        ws.title = title
        for r, row in enumerate(rows, start=1):
            for c, v in enumerate(row, start=1):
                if v is not None:
                    ws.cell(r, c, v)
        if setup:
            setup(ws)
        p = tmp_path / name
        wb.save(p)
        return p
    return _make


CLEAN = [["都道府県コード", "都道府県", "人口(人)", "世帯数(世帯)"],
         ["01", "北海道", 5100000, 2400000],
         ["02", "青森県", 1200000, 510000],
         ["03", "岩手県", 1180000, 490000]]

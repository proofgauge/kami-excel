import csv
from pathlib import Path

import pytest
from openpyxl import load_workbook

from kami_excel import fix
from kami_excel.textnorm import parse_number_text
from kami_excel.workbook import read_book


@pytest.mark.parametrize("value", [
    "00125", "-00123", "1234567890123456", "0.12345678901234567",
    "9" * 5000, "0." + "0" * 350 + "1",
])
def test_text_beyond_excel_precision_survives_import(tmp_path, value):
    path = tmp_path / "values.csv"
    path.write_text("地域,番号\n東," + value + "\n西,40\n", encoding="utf-8-sig")
    assert read_book(path).sheets[0].raw(2, 2) == value
    assert parse_number_text(value) is None


def test_csv_to_excel_reopens_with_exact_text(tmp_path):
    source = tmp_path / "source.csv"
    labels = ["00123", "1234567890123456", "0.1234567890123456789"]
    source.write_text("地域,登録番号,人数\n" + "".join(
        f"{area},{label},{i + 10}\n" for i, (area, label) in enumerate(zip("東西南", labels))
    ), encoding="utf-8-sig")
    out = tmp_path / "result"
    fix(source, out)
    book = load_workbook(next(out.glob("*.xlsx")))
    try:
        rows = list(book.worksheets[0].values)
        assert [row[1] for row in rows[1:]] == labels
        assert [row[2] for row in rows[1:]] == [10, 11, 12]
    finally:
        book.close()
    with next(out.glob("*_source.csv")).open(encoding="utf-8-sig", newline="") as f:
        assert [r[1] for r in list(csv.reader(f))[1:]] == labels


def test_locked_csv_rolls_back_workbook_and_log(tmp_path, monkeypatch):
    src = tmp_path / "sample.csv"
    src.write_text("地域,人数\n東,1\n西,2\n南,3\n", encoding="utf-8-sig")
    out = tmp_path / "out"
    fix(src, out)
    before = {p.name: p.read_bytes() for p in out.iterdir()}
    src.write_text("地域,人数\n東,10\n西,20\n南,30\n", encoding="utf-8-sig")
    original = Path.replace

    def locked(source, target):
        if target.name == "sample_sample.csv":
            raise PermissionError("locked")
        return original(source, target)

    monkeypatch.setattr(Path, "replace", locked)
    with pytest.raises(PermissionError, match="locked"):
        fix(src, out)
    assert {p.name: p.read_bytes() for p in out.iterdir()} == before


@pytest.mark.parametrize("raw", ["1234567890123456(25)", "0012(55)", ",(2)"])
def test_pair_split_preserves_identifiers(make_xlsx, tmp_path, raw):
    source = make_xlsx([["地域", "件数(内数)"], ["東", raw], ["西", "15(3)"], ["南", "28(4)"]])
    output = tmp_path / "pairs"
    fix(source, output)
    book = load_workbook(next(output.glob("*.xlsx")))
    try:
        assert raw in {v for row in book.worksheets[0].values for v in row}
    finally:
        book.close()

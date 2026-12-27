"""Re-open synthetic workbooks and CSVs to catch lost or reassigned records."""

import csv
import json

import pytest
from openpyxl import load_workbook

from kami_excel import diagnose, fix, merge_files
from kami_excel.cli import main


def _csv(path):
    with path.open(encoding="utf-8-sig", newline="") as f:
        return list(csv.reader(f))


def _rows(path):
    wb = load_workbook(path)
    try:
        return [list(row) for row in wb.active.values]
    finally:
        wb.close()


@pytest.mark.parametrize("first", [
    None, "集計中", "X", False, "=1+2", "00123", "1234567890123456", "0.123456789012345678",
])
def test_first_record_before_numeric_records(make_xlsx, tmp_path, first):
    rows = [["地域", "測定値"], ["東", first], ["西", 0], ["南", 7]]
    src = make_xlsx(rows)
    before = src.read_bytes()
    d = diagnose(src)
    assert d.layouts[0].logical[0].header_row_ids == [1]
    result = fix(src, tmp_path / "out")
    assert _rows(result.xlsx) == rows
    assert _csv(result.csvs[0])[1] == ["東", "" if first is None else str(first)]
    assert src.read_bytes() == before
    if first is None:
        assert "L1-09" in d.failed() and "L2-03" not in d.failed()
        assert any(w.rule == "L2-03" and w.cell == "A2" for w in d.warnings)
        assert any(w.rule == "L2-03" and w.cell == "A2" for w in result.warnings)
    if first == "=1+2":
        assert any(w.rule == "L2-06" and w.cell == "B2" for w in result.warnings)
        assert load_workbook(result.xlsx).active["B2"].data_type == "s"


def test_csv_first_and_last_identifiers_are_data(tmp_path):
    src = tmp_path / "members.csv"
    src.write_text("登録番号,地域,件数\n00123,東,\n12345,西,0\n1234567890123456,,\n", encoding="utf-8")
    result = fix(src, tmp_path / "out")
    assert _csv(result.csvs[0]) == _csv(src)
    wb = load_workbook(result.xlsx)
    assert wb.active["A2"].data_type == wb.active["A4"].data_type == "s"
    assert len(wb.sheetnames) == 1


@pytest.mark.parametrize("first", [10, 2024, "集計中"])
def test_blank_top_left_is_not_a_title(make_xlsx, tmp_path, first):
    rows = [[None, "金額"], ["北", first], ["南", 20]]
    result = fix(make_xlsx(rows), tmp_path / "out")
    assert _rows(result.xlsx) == [["項目名なし_A", "金額"], *rows[1:]]
    assert any(w.rule == "L1-05" for w in result.warnings)


def test_year_like_values_are_not_necessarily_subheadings(make_xlsx, tmp_path):
    rows = [["部署", "開始", "終了"], ["東", 2024, 2025], ["西", 1800, 2200]]
    result = fix(make_xlsx(rows), tmp_path / "out")
    assert _rows(result.xlsx) == rows
    assert any(w.rule == "L2-03" for w in result.warnings)


def test_empty_first_periods_survive_reshape(make_xlsx, tmp_path):
    src = make_xlsx([["支店", "2024年", "2025年"], ["東", None, None], ["西", 0, 7]])
    result = fix(src, tmp_path / "out")
    assert _rows(result.xlsx) == [
        ["支店", "時点", "値"], ["東", "2024年", None], ["東", "2025年", None],
        ["西", "2024年", 0], ["西", "2025年", 7],
    ]


@pytest.mark.parametrize("merged", [True, False])
def test_grouped_headers_and_first_blank_measure(make_xlsx, tmp_path, merged):
    rows = [["地区", "人口", None], [None, "男(人)", "女(人)"], ["東", None, None], ["西", 3, 4]]
    src = make_xlsx(rows, (lambda ws: ws.merge_cells("B1:C1")) if merged else None)
    assert _rows(fix(src, tmp_path / "out").xlsx) == [
        ["地区", "人口_男(人)", "人口_女(人)"], *rows[2:],
    ]


def test_measure_below_years_remains_a_header(make_xlsx, tmp_path):
    src = make_xlsx([["地区", "2024年", "2025年"], [None, "売上(円)", "売上(円)"], ["東", 3, 5]])
    assert _rows(fix(src, tmp_path / "out").xlsx) == [
        ["地区", "時点", "売上(円)"], ["東", "2024年", 3], ["東", "2025年", 5],
    ]


@pytest.mark.parametrize("lower", [None, [None, "女", "男"], [None, "男", "女"]])
def test_only_matching_full_headers_can_fold(make_xlsx, tmp_path, lower):
    top, sub = ["地域", "人口", None], [None, "男", "女"]
    rows = [top, sub, ["東", 1, 2], ["西", 3, 4], [None] * 3, top]
    if lower:
        rows.append(lower)
    rows.extend([["北", 5, 6], ["南", 7, 8]])
    wb = load_workbook(fix(make_xlsx(rows), tmp_path / "out").xlsx)
    assert len(wb.worksheets) == (1 if lower == sub else 2)
    assert [r for ws in wb for r in list(ws.values)[1:]] == [
        ("東", 1, 2), ("西", 3, 4), ("北", 5, 6), ("南", 7, 8),
    ]


@pytest.mark.parametrize("heading", ["会員番号", "会員ＩＤ", "会員コード", "識別子", "No."])
def test_missing_id_does_not_belong_to_previous_person(make_xlsx, tmp_path, heading):
    rows = [[heading, "氏名", "件数"], ["00123", "甲", 5], [None, "乙", 7], ["R5", "丙", 8]]
    src = make_xlsx(rows)
    d = diagnose(src)
    assert "L2-02" not in d.failed()
    assert [(w.rule, w.cell) for w in d.warnings] == [("L2-02", "A3")]
    result = fix(src, tmp_path / "out")
    assert _rows(result.xlsx) == rows
    assert _csv(result.csvs[0])[2] == ["", "乙", "7"]
    assert any(w.rule == "L2-02" and w.cell == "A3" for w in result.warnings)
    assert not any(c.rule == "L2-02" for c in result.changes)


def test_padded_tokens_with_generic_header_are_not_group_labels(make_xlsx, tmp_path):
    rows = [["会員", "区分", "件数"], ["001", "新規", 1], [None, "更新", 3], ["002", "新規", 2]]
    result = fix(make_xlsx(rows), tmp_path / "out")
    assert _rows(result.xlsx) == rows
    assert any(w.rule == "L2-02" and w.cell == "A3" for w in result.warnings)


def test_explicit_merged_id_and_repetition_marks(make_xlsx, tmp_path):
    src = make_xlsx([
        ["会員番号", "区分", "件数"], ["00123", "甲", 1], [None, "乙", 2],
        ["同上", "丙", 3], [None, "丁", 4], ["〃", "戊", 5],
    ], lambda ws: ws.merge_cells("A2:A3"))
    result = fix(src, tmp_path / "out")
    assert [row[0] for row in _rows(result.xlsx)[1:]] == ["00123", "00123", "00123", None, "〃"]
    assert {w.cell for w in result.warnings if w.rule == "L2-02"} == {"A5", "A6"}
    assert {i.cell for i in diagnose(src).by_rule()["L2-02"] if i.autofix} == {"A4"}


def test_group_label_but_not_total_can_be_filled(make_xlsx, tmp_path):
    src = make_xlsx([
        ["支店", "分類", "件数"], ["北", "新規", 1], [None, "更新", 2],
        [None, "合計", 3], ["南", "新規", 5],
    ])
    assert [r[0] for r in _rows(fix(src, tmp_path / "out").xlsx)[1:]] == ["北", "北", None, "南"]


@pytest.mark.parametrize("header,token", [
    ("売上(千円)", "1000円"), ("売上[千円]", "￥1,000"), ("売上(単位：千円)", "１０００円 ※1"),
    ("売上(千円)", "1234567890123456円"), ("重量(kg)", "2t"),
])
def test_header_unit_disagreement_blocks_numeric_conversion(make_xlsx, tmp_path, header, token):
    rows = [["支店", header, "件数"], ["北", token, "１２件"], ["南", "20", "３件"]]
    src = make_xlsx(rows)
    issues = [i for i in diagnose(src).by_rule()["L2-01"] if i.cell.startswith("B")]
    assert len(issues) == 1 and not issues[0].autofix and "単位" in issues[0].message
    result = fix(src, tmp_path / "out")
    assert _rows(result.xlsx) == [["支店", header, "件数(件)"], ["北", token, 12], ["南", "20", 3]]
    assert _csv(result.csvs[0])[1][1] == token
    assert any(r[:4] == ["要確認", "L2-01", "Sheet1", "B1"] for r in _csv(result.changes_csv))


def test_conflicting_note_does_not_impose_a_unit(make_xlsx, tmp_path):
    data = [["支店", "売上"], ["北", "1000円"], ["南", 20]]
    src = make_xlsx([["地域別集計"], ["単位：千円"], *data])
    result = fix(src, tmp_path / "out")
    assert _rows(result.xlsx) == data
    assert any(w.rule == "L2-01" and w.cell == "B3" for w in result.warnings)
    assert len(result.notes) == 2


def test_matching_units_are_not_appended_twice(make_xlsx, tmp_path):
    src = make_xlsx([["支店", "売上[円]", "数量"], ["単位", None, "件"], ["北", "200円", "２件"]])
    result = fix(src, tmp_path / "out")
    assert _rows(result.xlsx) == [["支店", "売上[円]", "数量(件)"], ["北", 200, 2]]
    assert not result.warnings


@pytest.mark.parametrize("value,fmt", [(0.25, "0.0%"), (0.25, "General"), ("0.25", "General")])
def test_percentage_scale_is_not_guessed(make_xlsx, tmp_path, value, fmt):
    data = [["支店", "達成率"], ["北", "12.5%"], ["南", value]]
    src = make_xlsx(data, lambda ws: setattr(ws["B3"], "number_format", fmt))
    result = fix(src, tmp_path / "out")
    assert _rows(result.xlsx) == data
    assert any("百分率" in w.action for w in result.warnings)
    assert load_workbook(result.xlsx).active["B3"].number_format == fmt


def test_unit_conflict_prevents_false_totals_pivot_and_merge(make_xlsx, tmp_path):
    data = [["地域", "2024年_販売(千円)", "2025年_販売(千円)"], ["北", "1000円", 3], ["南", 2, 4], ["合計", 1002, 7]]
    a, b = [make_xlsx(data, name=f"{s}.xlsx") for s in ("a", "b")]
    d = diagnose(a)
    assert not d.by_rule()["L3-09"][0].autofix and "K-01" not in d.failed()
    result = merge_files([a, b], tmp_path / "out", totals="separate")
    assert (result.groups, result.unmerged) == (0, 2)
    wb = load_workbook(result.xlsx)
    assert len(wb.worksheets) == 2
    assert all([list(row) for row in ws.values] == data for ws in wb)
    assert {"MERGE", "L2-01", "L3-09"} <= {w.rule for w in result.warnings}
    assert any(w.rule == "L2-01" and "合計" in w.action for w in result.warnings)


def test_cli_review_items_identify_cells_without_values(make_xlsx, tmp_path, capsys):
    src = make_xlsx([
        ["会員番号", "氏名", "売上(千円)"], [None, "未登録者", None], ["00123", "登録者", "12345円"],
    ])
    assert main(["fix", str(src), "-o", str(tmp_path / "out"), "--json"]) == 0
    items = json.loads(capsys.readouterr().out)["review_items"]
    assert {(w["rule"], w["location"]) for w in items} == {
        ("L2-01", "C1"), ("L2-02", "A2"), ("L2-03", "A2"),
    }
    assert not any(value in str(items) for value in ("未登録者", "12345円", "00123"))


def test_uncertain_id_is_a_review_not_a_fatal_score(make_xlsx, capsys):
    src = make_xlsx([["会員番号", "区分", "件数(件)"], ["001", "甲", 1], [None, "乙", 3], ["002", "丙", 2]])
    assert main(["diagnose", str(src), "--strict", "--json"]) == 0
    report = json.loads(capsys.readouterr().out)
    assert report["failed_rules"] == []
    assert report["score"]["levels"]["L2"]["score"] == 100
    assert report["review_items"][0]["location"] == "A3"
    assert main(["diagnose", str(src)]) == 0
    text = capsys.readouterr().out
    assert "採点対象外" in text and "Sheet1!A3" in text


def test_first_pair_with_invalid_digit_grouping_is_not_silently_rewritten(make_xlsx, tmp_path):
    rows = [["地域", "単価(税込)"], ["東", "1,2(3,4)"], ["西", "56(8)"], ["南", "23(7)"]]
    result = fix(make_xlsx(rows), tmp_path / "out")
    assert _rows(result.xlsx) == rows
    assert any(w.rule == "L1-07" and "桁区切り" in w.action for w in result.warnings)


def test_missing_right_header_and_text_first_record(make_xlsx, tmp_path):
    rows = [["地域", None], ["北", "集計中"], ["南", 0], ["東", 3]]
    result = fix(make_xlsx(rows), tmp_path / "out")
    assert _rows(result.xlsx) == [["地域", "項目名なし_B"], *rows[1:]]


def test_merged_title_and_multilevel_captions(make_xlsx, tmp_path):
    def setup(ws):
        for span in ("A1:C1", "A2:A3", "B2:C2"):
            ws.merge_cells(span)

    src = make_xlsx([
        ["昨年分"], ["地区", "位置", None], [None, "X", "Y"], ["北", 3, 4], ["東", 5, 6],
    ], setup)
    result = fix(src, tmp_path / "out")
    assert _rows(result.xlsx) == [["地区", "位置_X", "位置_Y"], ["北", 3, 4], ["東", 5, 6]]
    assert result.notes == [("Sheet1", "A1", "タイトル", "昨年分")]


def test_unit_note_applies_after_split_char_header_is_reassembled(make_xlsx, tmp_path):
    def setup(ws):
        ws.merge_cells("B3:C3")
        ws.merge_cells("B4:C4")

    src = make_xlsx([["単位：千円"], ["地域", "販", "売"], ["北", 3, None], ["東", 6, None]], setup)
    result = fix(src, tmp_path / "out")
    assert _rows(result.xlsx) == [["地域", "販売(千円)"], ["北", 3], ["東", 6]]


def test_cli_reports_unresolved_formula_without_expression(make_xlsx, tmp_path, capsys):
    src = make_xlsx([["地域", "数量"], ["東", "=12345+2"], ["北", 2], ["南", 3]])
    assert main(["fix", str(src), "-o", str(tmp_path / "out"), "--json"]) == 0
    items = json.loads(capsys.readouterr().out)["review_items"]
    assert any(w["rule"] == "L2-06" and w["location"] == "B2" for w in items)
    assert "12345" not in str(items)

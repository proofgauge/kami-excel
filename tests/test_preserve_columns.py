"""Synthetic files exercise the public fix/merge APIs and re-open their actual Excel and CSV outputs."""

import csv
import io
import json
import zipfile

import pytest
from openpyxl import load_workbook

from kami_excel import diagnose, fix, merge_files
from kami_excel.cli import main
from kami_excel.gui import run_job


def _csv(path):
    with path.open(encoding="utf-8-sig", newline="") as f:
        return list(csv.reader(f))


def _rows(sheet):
    return [list(r) for r in sheet.values]


@pytest.mark.parametrize("headers,reason", [
    (["2024年(人)", "2024年(世帯)", "2025年(人)", "2025年(世帯)"], "重複"),
    (["2024年_販売", "販売_2024年"], "重複"),
    (["2024年(人)", "2025年(千人)"], "単位"),
    (["2024年", "2025年(円)"], "単位"),
])
def test_ambiguous_pivot_keeps_every_column(make_xlsx, tmp_path, headers, reason):
    data = [["支店", *headers], ["本店", *range(1, len(headers) + 1)], ["分店", *range(10, 10 + len(headers))]]
    src = make_xlsx(data)
    issue, = diagnose(src).by_rule()["L3-09"]
    assert not issue.autofix and reason in issue.message
    result = fix(src, tmp_path / "out")
    assert _rows(load_workbook(result.xlsx).active) == data
    assert _csv(result.csvs[0]) == [list(map(str, row)) for row in data]
    assert any(w.rule == "L3-09" and reason in w.action for w in result.warnings)
    assert not any(c.rule == "L3-09" for c in result.changes)
    assert any(row[:2] == ["要確認", "L3-09"] for row in _csv(result.changes_csv))


def test_sparse_measures_keep_individual_units_and_notes(make_xlsx, tmp_path):
    src = make_xlsx([
        ["支店", "2024年_販売(円)", "2024年_人数(人)", "2025年_販売(円)"],
        ["本店", "30※1", "12※2", "10※3"], ["分店", 10, 2, 6],
    ])
    result = fix(src, tmp_path / "out")
    assert _rows(load_workbook(result.xlsx).active) == [
        ["支店", "時点", "販売(円)", "人数(人)", "販売(円)_注記", "人数(人)_注記"],
        ["本店", "2024年", 30, 12, "※1", "※2"], ["本店", "2025年", 10, None, "※3", None],
        ["分店", "2024年", 10, 2, None, None], ["分店", "2025年", 6, None, None, None],
    ]


def test_cli_reports_skipped_transformations_without_data_rows(make_xlsx, tmp_path, capsys):
    data = [["地区", "2024年(人)", "2025年(千人)"], ["本部", 114, 7], ["支部", 126, 6]]
    a = make_xlsx(data, name="a.xlsx")
    b = make_xlsx([["地区", "台数"], ["本部", 48]], name="b.xlsx")
    assert main(["fix", str(a), "-o", str(tmp_path / "out")]) == 0
    assert "要確認 [L3-09]" in capsys.readouterr().out
    assert main(["merge", str(a), str(b), "-o", str(tmp_path / "merged"), "--json"]) == 0
    items = json.loads(capsys.readouterr().out)["review_items"]
    assert {w["rule"] for w in items} == {"MERGE", "L3-09"}
    assert "本部" not in str(items)


def test_normalization_collision_does_not_poison_valid_merge(make_xlsx, tmp_path):
    bad = [["支店", "売上Ａ", "売上A"], ["本店", 21, 7], ["分店", 50, 15]]
    a = make_xlsx(bad, name="a.xlsx")
    b = make_xlsx([["支店", "売上A"], ["北", 11], ["南", 12]], name="b.xlsx")
    c = make_xlsx([["売上Ａ", "支店"], [31, "東"], [32, "西"]], name="c.xlsx")
    res = merge_files([a, b, c], tmp_path / "out")
    assert (res.groups, res.unmerged) == (1, 1)
    wb = load_workbook(res.xlsx)
    assert _rows(wb["a_Sheet1"]) == bad
    assert _rows(wb["結合"]) == [
        ["出典ファイル", "出典シート", "支店", "売上A"], ["b.xlsx", "Sheet1", "北", 11],
        ["b.xlsx", "Sheet1", "南", 12], ["c.xlsx", "Sheet1", "東", 31], ["c.xlsx", "Sheet1", "西", 32],
    ]
    assert any(w.rule == "MERGE" and w.sheet == "a.xlsx" and "売上Ａ" in w.action for w in res.warnings)


def test_real_heading_reserved_and_synthetic_numbers_not_used_to_match(make_xlsx, tmp_path):
    data = [["支店", "料金", "料金", "料金_2"], ["本店", 4, 12, 7], ["分店", 15, 19, 8]]
    res = merge_files([make_xlsx(data, name=n) for n in ("a.xlsx", "b.xlsx")], tmp_path / "out")
    assert (res.groups, res.unmerged) == (0, 2)
    for ws in load_workbook(res.xlsx):
        assert _rows(ws) == [["支店", "料金", "料金_3", "料金_2"], *data[1:]]


def test_merged_provenance_never_unified_or_given_duplicate_names(make_xlsx, tmp_path):
    data = [["支店", "出典ファイル", "出典シート", "出典シート_2", "人数"], ["本", "報告", "B", "C", 11], ["分", "報告", "B", "C", 12]]
    src = [make_xlsx(data, name=f"店{x}.xlsx", title=f"部署{x}") for x in ("A", "Ａ")]
    res = merge_files(src, tmp_path / "out", variants="all")
    rows = _rows(load_workbook(res.xlsx)["結合"])
    assert rows[0] == ["出典ファイル_2", "出典シート_3", *data[0]]
    assert [row[:2] for row in rows[1:]] == [["店A.xlsx", "部署A"]] * 2 + [["店Ａ.xlsx", "部署Ａ"]] * 2
    assert [row[2:] for row in rows[1:]] == data[1:] * 2


def test_separate_totals_cannot_rejoin_details(make_xlsx, tmp_path):
    files = [make_xlsx([["区分", "件数(件)"], ["新規", i], ["更新", 3], ["合計", i+3]], name=f"{i}.xlsx") for i in (1, 2)]
    res = merge_files(files, tmp_path / "out", totals="separate")
    wb = load_workbook(res.xlsx)
    assert (res.groups, res.unmerged) == (2, 0)
    assert [row[-1] for row in _rows(wb["結合"])[1:]] == [1, 3, 2, 3]
    assert [row[-1] for row in _rows(wb["結合2_合計行"])[1:]] == [4, 5]


def test_merge_protects_sources_even_when_output_is_an_input(make_xlsx, tmp_path, capsys):
    data = [["本部", "数量"], ["本", 4], ["分", 12]]
    a = make_xlsx(data, name="merged_tidy.xlsx")
    b = make_xlsx(data, name="b.xlsx")
    before = a.read_bytes()
    assert main(["merge", str(a), str(b), "-o", str(tmp_path)]) == 2
    assert "別の出力先" in capsys.readouterr().err
    assert a.read_bytes() == before
    assert not list(tmp_path.glob("*.csv"))
    with pytest.raises(ValueError, match="重複"):
        merge_files([b, b], tmp_path / "out")
    with pytest.raises(ValueError, match="入力フォルダ"):
        merge_files([tmp_path], tmp_path)


def test_output_names_and_text_cannot_be_reinterpreted(make_xlsx, tmp_path):
    def literal(ws):
        ws["A1"].data_type = "s"
        ws["B4"].data_type = "s"

    src = make_xlsx([["=見出し", "人数"], ["分", 4], ["本", 12], ["注記", "=未確定"]], literal, title="changes")
    res = fix(src, tmp_path / "out")
    assert res.csvs[0] != res.changes_csv
    assert _csv(res.csvs[0])[0][0] == "=見出し"
    assert _csv(res.changes_csv)[0][0] == "種別"
    assert not any(c.data_type == "f" for ws in load_workbook(res.xlsx) for row in ws for c in row)
    assert "L2-06" not in diagnose(res.xlsx).failed()


def test_long_names_and_serialization_failure_leave_old_outputs(make_xlsx, tmp_path):
    files = [make_xlsx([["支店", f"計測{i}"], ["甲", 3], ["乙", 8]], name="同" * 33 + f"{i}.xlsx") for i in range(3)]
    out = tmp_path / "out"
    res = merge_files(files, out)
    assert len(set(res.csvs)) == len(load_workbook(res.xlsx).sheetnames) == 3
    before = {p.name: p.read_bytes() for p in out.iterdir()}
    bad = tmp_path / "bad.csv"
    bad.write_text("支店,個数\n" + "a"*32768 + ",12\n分,1\n", encoding="utf-8")
    with pytest.raises(ValueError, match="32,767"):
        merge_files([*files, bad], out)
    assert {p.name: p.read_bytes() for p in out.iterdir()} == before


def test_gui_exports_two_files_with_same_stem_and_respects_no_melt(make_xlsx, tmp_path):
    src = tmp_path / "in"
    src.mkdir()
    make_xlsx([["支店", "2024年", "2025年"], ["本", 7, 2]], name="in/支店.xlsx")
    (src / "支店.csv").write_text("支店,2024年,2025年\n本,8,4\n", encoding="utf-8")
    response = run_job(tmp_path, melt=False)
    with zipfile.ZipFile(tmp_path / "out" / "all.zip") as archive:
        files = [f for f in response["files"] if f.endswith(".xlsx")]
        assert len(files) == 2
        rows = [_rows(load_workbook(io.BytesIO(archive.read(f))).active) for f in files]
        assert sorted(table[1] for table in rows) == [["本", 7, 2], ["本", 8, 4]]


def test_identical_counts_in_independent_columns_remain_independent(make_xlsx, tmp_path):
    rows = [["支店", "男", "女", "東", "西"], ["本", 1, 1, 2, 2], ["分", 3, 3, 4, 4]]
    result = fix(make_xlsx(rows), tmp_path / "out")
    assert _rows(load_workbook(result.xlsx).active) == rows


def test_actual_merged_value_under_split_header_still_collapses(make_xlsx, tmp_path):
    def merge(ws):
        ws.merge_cells("B2:C2")
        ws.merge_cells("B3:C3")
    rows = [["支店", "販", "売"], ["本", 4, None], ["分", 6, None]]
    result = fix(make_xlsx(rows, merge), tmp_path / "out")
    assert _rows(load_workbook(result.xlsx).active) == [["支店", "販売"], ["本", 4], ["分", 6]]

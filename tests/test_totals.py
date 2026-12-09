"""K-01 / K-02: total rows/columns and 合計範囲漏れ (advisory; never scored)."""
from openpyxl import load_workbook

from kami_excel import diagnose, fix, score
from kami_excel.totals import analyze_totals, is_total_label

H = ["地域", "区分", "合計", "男", "女"]


def test_labels():
    for s in ["合計", "小計", "総計", "総数", "計", "男性計", "東京都計", "合 計", "総　数", "全国"]:
        assert is_total_label(s), s
    for s in ["統計", "会計", "設計", "累計表", "再掲(合計)", "その他", "東京都"]:
        assert not is_total_label(s), s


def test_row_totals_verified_with_subtotals_and_grand_total():
    R = [["東京", "A", 30, 10, 20], ["東京", "B", 50, 20, 30], ["東京", "計", 80, 30, 50],
         ["大阪", "A", 10, 5, 5], ["大阪", "B", 20, 10, 10], ["大阪", "計", 30, 15, 15], ["合計", None, 110, 45, 65]]
    f = analyze_totals(H, R)
    assert [(x.kind, x.index, x.status) for x in f if x.kind == "row"] == [("row", 2, "verified"), ("row", 5, "verified"), ("row", 6, "verified")]
    assert [(x.index, x.status) for x in f if x.kind == "col"] == [(2, "verified")]


def test_total_on_top():
    R = [["合計", None, 100, 60, 40], ["A", None, 30, 20, 10], ["B", None, 70, 40, 30]]
    assert [x.status for x in analyze_totals(H, R) if x.kind == "row"] == ["verified"]


def test_range_omission_detected_in_row_and_column():
    R = [["A", None, 30, 20, 10], ["B", None, 70, 40, 30], ["合計", None, 90, 60, 40]]   # 90 should be 100
    row = [x for x in analyze_totals(H, R) if x.kind == "row"][0]
    assert row.status == "mismatch" and row.mismatches == [(2, 90.0, 100.0)]
    H2 = ["地域", "総数", "男", "女"]
    R2 = [["A", 30, 10, 20], ["B", 50, 20, 31], ["C", 20, 10, 10], ["D", 5, 2, 3]]
    col = analyze_totals(H2, R2)[0]
    assert col.kind == "col" and col.status == "mismatch" and col.mismatches[0][0] == 1


def test_rounding_tolerance_for_large_values():
    R = [["A", 1000, 600, 400], ["B", 2001, 1000, 1000], ["合計", 3001, 1600, 1400]]
    # 1000+2001=3001 ok; 600+1000=1600 ok; 400+1000=1400 ok
    assert analyze_totals(["地域", "x", "y", "z"], R)[0].status == "verified"
    R = [["A", 1000, 600, 400], ["B", 2000, 1000, 1000], ["合計", 3001, 1600, 1400]]  # off by one on a large number: rounding
    assert analyze_totals(["地域", "x", "y", "z"], R)[0].status == "verified"


def test_weak_label_zenkoku_only_when_it_adds_up():
    R = [["全国", 9], ["東京", 1], ["大阪", 2], ["北海道", 3]]
    assert analyze_totals(["都道府県", "人口"], R) == []
    R = [["全国", 6], ["東京", 1], ["大阪", 2], ["北海道", 3]]
    assert analyze_totals(["都道府県", "人口"], R)[0].status == "verified"


def test_diagnose_gives_advisories_without_changing_score(make_xlsx):
    rows = [["地域", "人口(人)", "男(人)", "女(人)"], ["A", 30, 20, 10], ["B", 70, 40, 30], ["合計", 90, 60, 40]]
    d = diagnose(make_xlsx(rows))
    k2 = [i for i in d.issues if i.rule == "K-02"]
    assert k2 and "合計範囲" in k2[0].message
    s = score(d)
    assert all("K-01" not in v.evaluated and "K-02" not in v.failed for v in s.levels.values())


def test_fix_flags_by_default_and_never_moves_mismatch(make_xlsx, tmp_path):
    rows = [["地域", "人口(人)", "男(人)", "女(人)"], ["A", 30, 20, 10], ["B", 70, 40, 30], ["合計", 90, 60, 40]]
    r = fix(make_xlsx(rows), tmp_path / "o", totals="separate")
    wb = load_workbook(r.xlsx)
    assert wb.sheetnames[0] == "Sheet1" and "Sheet1_合計行" not in wb.sheetnames
    assert wb.worksheets[0].max_row == 4                      # mismatching total stays in place
    assert any(w.rule == "K-02" for w in r.warnings)


def test_fix_separate_moves_verified_rows_and_columns(make_xlsx, tmp_path):
    rows = [["地域", "合計(人)", "男(人)", "女(人)"], ["A", 30, 20, 10], ["B", 70, 40, 30], ["合計", 100, 60, 40]]
    r = fix(make_xlsx(rows), tmp_path / "o", totals="separate")
    wb = load_workbook(r.xlsx)
    assert "Sheet1_合計行" in wb.sheetnames and "Sheet1_合計列" in wb.sheetnames
    main = [list(x) for x in wb["Sheet1"].iter_rows(values_only=True)]
    assert main == [["地域", "男(人)", "女(人)"], ["A", 20, 10], ["B", 40, 30]]
    tot_rows = [list(x) for x in wb["Sheet1_合計行"].iter_rows(values_only=True)]
    assert tot_rows[1][0] == "合計"
    tot_cols = [list(x) for x in wb["Sheet1_合計列"].iter_rows(values_only=True)]
    assert tot_cols[0] == ["地域", "合計(人)"] and tot_cols[2] == ["B", 70]
    # the data table now sums correctly (no double counting)
    assert sum(x[1] for x in main[1:]) == 60


def test_fix_flag_leaves_totals_and_logs(make_xlsx, tmp_path):
    rows = [["地域", "合計(人)", "男(人)", "女(人)"], ["A", 30, 20, 10], ["B", 70, 40, 30], ["合計", 100, 60, 40]]
    r = fix(make_xlsx(rows), tmp_path / "o")
    wb = load_workbook(r.xlsx)
    assert wb.sheetnames == ["Sheet1"]
    assert wb["Sheet1"].max_row == 4
    assert any(w.rule == "K-01" for w in r.warnings)


def test_range_omission_single_column_total_row_names_the_missing_row():
    # =SUM(B2:B3) that stops one row short (愛知 is left out): 12+9 = 21 but the rows add up to 28
    R = [["東京", 12], ["大阪", 9], ["愛知", 7], ["合計", 21]]
    f = analyze_totals(["都府", "施設数"], R)[0]
    assert f.status == "mismatch" and f.omitted == (2,) and f.mismatches == [(1, 21.0, 28.0)]
    R = [["東京", 12], ["大阪", 9], ["愛知", 7], ["合計", 28]]
    assert analyze_totals(["都府", "施設数"], R)[0].status == "verified"
    R = [["東京", 12], ["大阪", 9], ["愛知", 7], ["合計", 1000]]  # no sub-range explains it: only "unverified"
    assert analyze_totals(["都府", "施設数"], R)[0].status == "unverified"

import csv
import hashlib

from openpyxl import load_workbook
from openpyxl.styles import PatternFill

from conftest import CLEAN
from kami_excel import diagnose, fix, score
from kami_excel.samples import make_demo, patch_xlsx


def rows_of(path, sheet=None):
    wb = load_workbook(path)
    ws = wb[sheet] if sheet else wb.worksheets[0]
    return [list(r) for r in ws.iter_rows(values_only=True)]


def test_merged_cells_unmerged_and_filled(make_xlsx, tmp_path):
    rows = [["都道府県", "市区町村", "人口(人)"], ["東京都", "千代田区", 1], [None, "中央区", 2]]
    r = fix(make_xlsx(rows, lambda ws: ws.merge_cells("A2:A3")), tmp_path / "o")
    out = rows_of(r.xlsx)
    assert out[2][0] == "東京都"
    assert not load_workbook(r.xlsx).worksheets[0].merged_cells.ranges
    assert any(c.rule == "L1-12" for c in r.changes)


def test_two_tables_split_into_sheets(make_xlsx, tmp_path):
    rows = CLEAN + [[None]] * 2 + [["地域", "施設数(か所)"], ["北海道", 3], ["青森県", 2]]
    r = fix(make_xlsx(rows), tmp_path / "o")
    names = load_workbook(r.xlsx).sheetnames
    assert names[:2] == ["Sheet1_表1", "Sheet1_表2"]


def test_blank_row_and_column_removed(make_xlsx, tmp_path):
    rows = [r[:2] + [None] + r[2:] for r in CLEAN[:2]] + [[None]] + [r[:2] + [None] + r[2:] for r in CLEAN[2:]]
    r = fix(make_xlsx(rows), tmp_path / "o")
    assert rows_of(r.xlsx) == [list(x) for x in CLEAN]


def test_folded_table_stacked(make_xlsx, tmp_path):
    head = ["地域", "人口(人)"]
    rows = [head + [None] + head, ["北海道", 1, None, "岩手県", 3], ["青森県", 2, None, "宮城県", 4]]
    r = fix(make_xlsx(rows), tmp_path / "o")
    assert rows_of(r.xlsx) == [head, ["北海道", 1], ["青森県", 2], ["岩手県", 3], ["宮城県", 4]]


def test_spaces_newlines_platform_chars(make_xlsx, tmp_path):
    rows = [["地域名", "出荷本数①\n(本)"], ["伊 勢 市", 1], ["津 市", 2], ["鎮痛剤\nA-1", 3]]
    r = fix(make_xlsx(rows), tmp_path / "o")
    out = rows_of(r.xlsx)
    assert out[0] == ["地域名", "出荷本数(1)(本)"]
    assert [x[0] for x in out[1:]] == ["伊勢市", "津市", "鎮痛剤A-1"]


def test_numbers_units_footnotes(make_xlsx, tmp_path):
    rows = [["地域", "金額"], ["A", "１,２３４円"], ["B", "▲50円"], ["C", "2,000円※1"]]
    r = fix(make_xlsx(rows), tmp_path / "o")
    out = rows_of(r.xlsx)
    assert out[0] == ["地域", "金額(円)", "金額(円)_注記"]
    assert [x[1] for x in out[1:]] == [1234, -50, 2000]
    assert out[3][2] == "※1"


def test_mixed_units_are_not_converted(make_xlsx, tmp_path):
    rows = [["地域", "量"], ["A", "10kg"], ["B", "2t"], ["C", "5"]]
    r = fix(make_xlsx(rows), tmp_path / "o")
    out = rows_of(r.xlsx)
    assert out[1][1] == "10kg" and out[3][1] == 5
    assert any(w.rule == "L2-01" for w in r.warnings)


def test_two_numbers_split(make_xlsx, tmp_path):
    rows = [["地域", "売上金額(費用総額)"], ["A", "1,200(300)"], ["B", "900(250)"]]
    out = rows_of(fix(make_xlsx(rows), tmp_path / "o").xlsx)
    assert out == [["地域", "売上金額", "費用総額"], ["A", 1200, 300], ["B", 900, 250]]


def test_omissions_filled_but_not_total_rows(make_xlsx, tmp_path):
    rows = [["都道府県", "市区町村", "人口(人)"], ["東京都", "千代田区", 1], [None, "中央区", 2], ["〃", "港区", 3], ["合計", None, 6]]
    out = rows_of(fix(make_xlsx(rows), tmp_path / "o").xlsx)
    assert [x[0] for x in out[1:]] == ["東京都", "東京都", "東京都", "合計"]
    assert out[4][1] is None


def test_two_row_header_combined(make_xlsx, tmp_path):
    rows = [["地域", "人口", None], [None, "男(人)", "女(人)"], ["北海道", 1, 2]]
    def setup(ws):
        ws.merge_cells("B1:C1")
        ws.merge_cells("A1:A2")
    out = rows_of(fix(make_xlsx(rows, setup), tmp_path / "o").xlsx)
    assert out[0] == ["地域", "人口_男(人)", "人口_女(人)"]


def test_other_detail_split(make_xlsx, tmp_path):
    rows = [["回答者", "方式", "件数(件)"], ["A", "直営", 1], ["B", "その他（委託）", 2]]
    out = rows_of(fix(make_xlsx(rows), tmp_path / "o").xlsx)
    assert out[0] == ["回答者", "方式", "方式_その他詳細", "件数(件)"]
    assert out[2][1:3] == ["その他", "委託"]


def test_formula_replaced_by_cached_value(make_xlsx, tmp_path):
    rows = [r[:] for r in CLEAN] + [["99", "合計", "=SUM(C2:C4)", 1]]
    p = make_xlsx(rows)
    patch_xlsx(p, cached={(0, "C5"): 7480000})
    out = rows_of(fix(p, tmp_path / "o").xlsx)
    assert out[4][2] == 7480000


def test_formula_without_cache_is_kept_and_warned(make_xlsx, tmp_path):
    rows = [r[:] for r in CLEAN] + [["99", "合計", "=SUM(C2:C4)", 1]]
    r = fix(make_xlsx(rows), tmp_path / "o")
    assert any(w.rule == "L2-06" for w in r.warnings)
    assert load_workbook(r.xlsx).worksheets[0]["C5"].data_type == "s"


def test_wareki_converted_and_original_kept(make_xlsx, tmp_path):
    rows = [["年度", "人口(人)"], ["平成30年度", 1], ["令和元年度", 2]]
    out = rows_of(fix(make_xlsx(rows), tmp_path / "o").xlsx)
    assert out[0] == ["年度", "年度_和暦", "人口(人)"]
    assert out[1][:2] == ["2018年度", "平成30年度"] and out[2][0] == "2019年度"


def test_prefecture_official_and_code(make_xlsx, tmp_path):
    rows = [["都道府県", "人口(人)"], ["東京", 1], ["大阪", 2], ["北海道", 3]]
    out = rows_of(fix(make_xlsx(rows), tmp_path / "o").xlsx)
    assert out[0] == ["都道府県", "都道府県コード", "人口(人)"]
    assert out[1][:2] == ["東京都", "13"] and out[2][:2] == ["大阪府", "27"] and out[3][:2] == ["北海道", "01"]


def test_prefecture_mixed_with_national_total(make_xlsx, tmp_path):
    rows = [["都道府県", "人口(人)"], ["全国", 9], ["東京", 1], ["大阪", 2], ["北海道", 3]]
    r = fix(make_xlsx(rows), tmp_path / "o")
    out = rows_of(r.xlsx)
    assert out[1][:2] == ["全国", None] and out[2][:2] == ["東京都", "13"]
    assert diagnose(r.xlsx).issues == []


def test_wide_to_long(make_xlsx, tmp_path):
    rows = [["地域", "2021年(人)", "2022年(人)"], ["北海道", 1, 2], ["青森県", 4, 5]]
    out = rows_of(fix(make_xlsx(rows), tmp_path / "o").xlsx)
    assert out == [["地域", "時点", "値(人)"], ["北海道", "2021年", 1], ["北海道", "2022年", 2],
                   ["青森県", "2021年", 4], ["青森県", "2022年", 5]]


def test_no_melt_option(make_xlsx, tmp_path):
    rows = [["地域", "2021年(人)", "2022年(人)"], ["北海道", 1, 2]]
    out = rows_of(fix(make_xlsx(rows), tmp_path / "o", melt=False).xlsx)
    assert out[0] == ["地域", "2021年(人)", "2022年(人)"]


def test_format_memo_column(make_xlsx, tmp_path):
    def setup(ws):
        ws["C3"].fill = PatternFill("solid", fgColor="FFFF00")
    out = rows_of(fix(make_xlsx(CLEAN, setup), tmp_path / "o").xlsx)
    assert out[0][-1] == "書式メモ" and "FFFF00" in out[2][-1] and out[1][-1] is None


def test_hidden_rows_kept_by_default_dropped_on_request(make_xlsx, tmp_path):
    def setup(ws):
        ws.row_dimensions[3].hidden = True
    p = make_xlsx(CLEAN, setup)
    assert len(rows_of(fix(p, tmp_path / "a").xlsx)) == 4
    assert len(rows_of(fix(p, tmp_path / "b", drop_hidden=True).xlsx)) == 3


def test_notes_and_textbox_moved_to_notes_sheet(make_xlsx, tmp_path):
    p = make_xlsx([["人口調査"], [None]] + CLEAN + [[None], ["注1 速報値"]])
    patch_xlsx(p, textboxes=[(0, 2, 6, "※テキストボックス")])
    r = fix(p, tmp_path / "o")
    notes = rows_of(r.xlsx, "注記")
    texts = [n[3] for n in notes[1:]]
    assert "人口調査" in texts and "注1 速報値" in texts and "※テキストボックス" in texts


def test_csv_output_quotes_commas_and_has_bom(make_xlsx, tmp_path):
    rows = [["名称", "人数(人)"], ["A, B 合同", 1], ["C", 2]]
    r = fix(make_xlsx(rows), tmp_path / "o")
    raw = r.csvs[0].read_bytes()
    assert raw.startswith(b"\xef\xbb\xbf")
    assert '"A, B 合同"' in raw.decode("utf-8-sig")
    with open(r.csvs[0], encoding="utf-8-sig", newline="") as f:
        assert list(csv.reader(f))[1] == ["A, B 合同", "1"]


def test_change_log_written(make_xlsx, tmp_path):
    rows = [["地域", "金額"], ["A", "１,２３４円"], ["B", "5円"]]
    r = fix(make_xlsx(rows), tmp_path / "o")
    text = r.changes_csv.read_text(encoding="utf-8-sig")
    assert "L2-01" in text and "１,２３４円" in text


def test_original_file_untouched(tmp_path):
    p = make_demo(tmp_path / "demo.xlsx")
    h = hashlib.sha256(p.read_bytes()).hexdigest()
    fix(p, tmp_path / "o")
    assert hashlib.sha256(p.read_bytes()).hexdigest() == h


def test_round_trip_is_stable(tmp_path):
    """fix(fix(x)) changes nothing structural: the output is already tidy."""
    p = make_demo(tmp_path / "demo.xlsx")
    r1 = fix(p, tmp_path / "o1")
    for sheet in load_workbook(r1.xlsx).sheetnames:
        if sheet == "注記":
            continue
        before = rows_of(r1.xlsx, sheet)
        # re-fix a single-sheet copy
        from openpyxl import Workbook
        wb = Workbook()
        ws = wb.active
        for row in before:
            ws.append(row)
        single = tmp_path / f"{sheet}.xlsx"
        wb.save(single)
        r2 = fix(single, tmp_path / f"o2_{sheet}")
        assert rows_of(r2.xlsx) == before
        assert [c for c in r2.changes if c.rule not in ("L3-09",)] == []


def test_demo_score_improves(tmp_path):
    p = make_demo(tmp_path / "demo.xlsx")
    before = score(diagnose(p))
    after = score(diagnose(fix(p, tmp_path / "o").xlsx))
    assert [before.levels[l].score for l in (1, 2, 3)] == [0, 0, 0]
    for l in (1, 2, 3):
        assert after.levels[l].score > before.levels[l].score
    assert after.soumu_passed > before.soumu_passed
    # the okurigana proposal (取組済 / 取り組み済み / 取組み済) is not applied automatically: 60 until a person agrees
    assert after.levels[2].score == 60 and "L2-04" in after.levels[2].failed
    allr = score(diagnose(fix(p, tmp_path / "o2", variants="all").xlsx))
    assert allr.levels[2].score == 100


def test_notes_to_csv_option(make_xlsx, tmp_path):
    p = make_xlsx([["人口調査"], [None]] + CLEAN)
    r = fix(p, tmp_path / "o", notes="csv")
    assert load_workbook(r.xlsx).sheetnames == ["Sheet1"]
    assert "人口調査" in (tmp_path / "o" / "t_notes.csv").read_text(encoding="utf-8-sig")

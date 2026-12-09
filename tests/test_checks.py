"""One synthetic fixture per check: the check fires on the problem and stays silent on a clean table."""
from openpyxl.styles import Font, PatternFill

from conftest import CLEAN
from kami_excel import diagnose
from kami_excel.samples import patch_xlsx


def failed(p):
    return diagnose(p).failed()


def test_clean_table_has_no_issues(make_xlsx):
    d = diagnose(make_xlsx(CLEAN))
    assert d.issues == [], [i.message for i in d.issues]


def test_L1_01_unreadable_format(tmp_path):
    p = tmp_path / "old.xls"
    p.write_bytes(b"\xd0\xcf\x11\xe0")
    assert "L1-01" in failed(p)


def test_L1_02_two_tables(make_xlsx):
    rows = CLEAN + [[None]] * 2 + [["地域", "施設数(か所)"], ["北海道", 3], ["青森県", 2]]
    assert "L1-02" in failed(make_xlsx(rows))


def test_L1_03_blank_row_inside_table(make_xlsx):
    rows = CLEAN[:2] + [[None]] + CLEAN[2:]
    d = diagnose(make_xlsx(rows))
    assert "L1-03" in d.failed() and "L1-02" not in d.failed()


def test_L1_03_spacer_column(make_xlsx):
    rows = [r[:2] + [None] + r[2:] for r in CLEAN]
    d = diagnose(make_xlsx(rows))
    assert "L1-03" in d.failed() and "L1-02" not in d.failed()


def test_L1_03_folded_table(make_xlsx):
    head = ["地域", "人口(人)"]
    rows = [head + [None] + head, ["北海道", 1, None, "岩手県", 3], ["青森県", 2, None, "宮城県", 4]]
    d = diagnose(make_xlsx(rows))
    assert "L1-03" in d.failed() and "L1-02" not in d.failed()


def test_L1_04_note_outside_table(make_xlsx):
    rows = CLEAN + [[None], ["注1 速報値"]]
    assert "L1-04" in failed(make_xlsx(rows))


def test_L1_05_missing_header(make_xlsx):
    rows = [["都道府県", None, "世帯数(世帯)"], ["北海道", 5, 2], ["青森県", 1, 5]]
    assert "L1-05" in failed(make_xlsx(rows))


def test_L1_06_spacing(make_xlsx):
    rows = [r[:] for r in CLEAN]
    rows[1][1] = "北 海 道"
    rows[2][1] = "青森県 "
    rows[0][2] = "人口\n(人)"
    d = diagnose(make_xlsx(rows))
    assert len([i for i in d.issues if i.rule == "L1-06"]) == 3


def test_L1_06_person_name_is_not_flagged(make_xlsx):
    rows = [["氏名", "点数(点)"], ["山田 太郎", 80], ["佐藤 花子", 90]]
    assert "L1-06" not in failed(make_xlsx(rows))


def test_L1_07_two_numbers_in_cell(make_xlsx):
    rows = [["地域", "売上金額(費用総額)"], ["A", "1,200(300)"], ["B", "900(250)"]]
    assert "L1-07" in failed(make_xlsx(rows))


def test_L1_08_platform_chars(make_xlsx):
    rows = [r[:] for r in CLEAN]
    rows[0][2] = "人口①(人)"
    assert "L1-08" in failed(make_xlsx(rows))


def test_L1_09_blank_and_zero(make_xlsx):
    rows = [r[:] for r in CLEAN]
    rows[1][2] = 0
    rows[2][2] = None
    assert "L1-09" in failed(make_xlsx(rows))


def test_L1_10_textbox(make_xlsx):
    p = make_xlsx(CLEAN)
    patch_xlsx(p, textboxes=[(0, 2, 6, "※速報値")])
    d = diagnose(p)
    assert "L1-10" in d.failed()
    assert any("速報値" in i.message for i in d.issues if i.rule == "L1-10")


def test_L1_11_format_meaning(make_xlsx):
    def setup(ws):
        ws["C3"].fill = PatternFill("solid", fgColor="FFFF00")
    assert "L1-11" in failed(make_xlsx(CLEAN, setup))


def test_L1_11_uniform_header_style_is_fine(make_xlsx):
    def setup(ws):
        for c in ws[1]:
            c.font = Font(bold=True)
    assert "L1-11" not in failed(make_xlsx(CLEAN, setup))


def test_L1_12_merged(make_xlsx):
    rows = [["都道府県", "市区町村", "人口(人)"], ["東京都", "千代田区", 1], [None, "中央区", 2]]
    assert "L1-12" in failed(make_xlsx(rows, lambda ws: ws.merge_cells("A2:A3")))


def test_L1_12_one_char_per_cell(make_xlsx):
    rows = [["課", "長", "人数(人)"], ["総", "務", 3], ["人", "事", 4]]
    d = diagnose(make_xlsx(rows))
    assert any("課長" in i.message for i in d.issues if i.rule == "L1-12")


def test_L1_12_categorical_single_chars_not_flagged(make_xlsx):
    rows = [["区分", "性別", "回答", "人数(人)"], ["A", "男", "有", 3], ["B", "女", "無", 4]]
    assert "L1-12" not in failed(make_xlsx(rows))


def test_L1_13_hidden_row(make_xlsx):
    def setup(ws):
        ws.row_dimensions[3].hidden = True
    assert "L1-13" in failed(make_xlsx(CLEAN, setup))


def test_L1_14_L1_15_csv(tmp_path):
    p = tmp_path / "x.csv"
    p.write_text('地域,人口(人)\n"北海\n道",1\n青森県,1,200\n', encoding="utf-8")
    f = failed(p)
    assert {"L1-14", "L1-15"} <= f


def test_csv_plain_numbers_are_numbers(tmp_path):
    p = tmp_path / "ok.csv"
    p.write_text("都道府県コード,都道府県,人口(人)\n01,北海道,5100000\n02,青森県,1200000\n", encoding="utf-8")
    assert diagnose(p).issues == []


def test_L2_01_text_numbers(make_xlsx):
    rows = [r[:] for r in CLEAN]
    rows[1][2] = "５,１００,０００"
    rows[2][2] = "1,200,000人"
    rows[3][3] = "▲490"
    d = diagnose(make_xlsx(rows))
    assert len([i for i in d.issues if i.rule == "L2-01"]) == 3


def test_L2_01_secret_symbol_is_allowed(make_xlsx):
    rows = [r[:] for r in CLEAN] + [["注", "Xは秘匿"]]
    rows[2][2] = "X"
    assert "L2-01" not in failed(make_xlsx(rows))


def test_L2_02_omissions(make_xlsx):
    rows = [["都道府県", "市区町村", "人口(人)"], ["東京都", "千代田区", 1], [None, "中央区", 2], ["〃", "港区", 3]]
    d = diagnose(make_xlsx(rows))
    assert len([i for i in d.issues if i.rule == "L2-02"]) == 2


def test_L2_02_total_row_not_flagged(make_xlsx):
    rows = [["都道府県", "市区町村", "人口(人)"], ["東京都", "千代田区", 1], ["東京都", "中央区", 2], ["合計", None, 3]]
    assert "L2-02" not in failed(make_xlsx(rows))


def test_L2_03_duplicate_and_two_row_header(make_xlsx):
    rows = [["地域", "人口(人)", "人口(人)"], ["北海道", 1, 2], ["青森県", 3, 4]]
    assert "L2-03" in failed(make_xlsx(rows))
    rows2 = [["地域", "人口", None], [None, "男(人)", "女(人)"], ["北海道", 1, 2], ["青森県", 3, 4]]
    assert "L2-03" in failed(make_xlsx(rows2, lambda ws: ws.merge_cells("B1:C1"), name="b.xlsx"))


def test_L2_05_other_detail(make_xlsx):
    rows = [["回答者", "方式", "件数(件)"], ["A", "直営", 1], ["B", "その他（委託）", 2], ["C", "直営", 3]]
    assert "L2-05" in failed(make_xlsx(rows))


def test_L2_06_formula(make_xlsx):
    rows = [r[:] for r in CLEAN] + [["99", "合計", "=SUM(C2:C4)", 1]]
    assert "L2-06" in failed(make_xlsx(rows))


def test_L3_01_title_above(make_xlsx):
    rows = [["人口調査"], [None]] + CLEAN
    assert "L3-01" in failed(make_xlsx(rows))


def test_L3_03_undefined_symbol(make_xlsx):
    rows = [r[:] for r in CLEAN]
    rows[2][2] = "***"
    assert "L3-03" in failed(make_xlsx(rows))


def test_L3_04_no_unit(make_xlsx):
    rows = [["都道府県コード", "都道府県", "人口"], ["01", "北海道", 5], ["02", "青森県", 1]]
    assert "L3-04" in failed(make_xlsx(rows))


def test_L3_04_unit_note_above_table(make_xlsx):
    rows = [["(単位:人)"], [None], ["都道府県コード", "都道府県", "人口"], ["01", "北海道", 5], ["02", "青森県", 1]]
    assert "L3-04" not in failed(make_xlsx(rows))


def test_L3_05_wareki(make_xlsx):
    rows = [["年度", "人口(人)"], ["平成30年度", 1], ["令和元年度", 2]]
    assert "L3-05" in failed(make_xlsx(rows))


def test_L3_05_wareki_with_seireki_is_fine(make_xlsx):
    rows = [["西暦", "和暦", "人口(人)"], ["2018年度", "平成30年度", 1], ["2019年度", "令和元年度", 2]]
    assert "L3-05" not in failed(make_xlsx(rows))


def test_L3_06_prefecture_abbrev(make_xlsx):
    rows = [["都道府県", "人口(人)"], ["東京", 1], ["大阪", 2], ["北海道", 3]]
    assert "L3-06" in failed(make_xlsx(rows))


def test_L3_09_wide_years(make_xlsx):
    rows = [["地域", "2021年(人)", "2022年(人)", "2023年(人)"], ["北海道", 1, 2, 3], ["青森県", 4, 5, 6]]
    assert "L3-09" in failed(make_xlsx(rows))


def test_every_issue_cites_a_rule_with_a_quote(make_xlsx):
    from kami_excel.rules import RULES
    d = diagnose(make_xlsx([["人口調査"], [None]] + CLEAN))
    assert d.issues
    for i in d.issues:
        r = RULES[i.rule]
        assert r.citations and r.citations[0].quote and r.citations[0].page > 0

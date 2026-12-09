"""L2-04 表記ゆれ (rule text p.21: 「表記揺れのない統一された文字列」)."""
from openpyxl import load_workbook

from kami_excel import diagnose, fix, score
from kami_excel.variants import find_variants


def col(rows):
    return [r[0] for r in rows]


def groups(header, vals):
    return {g.canonical: g for g in find_variants(header, vals)}


def test_width_space_are_safe():
    g = find_variants("区分", ["ＡＢ", "AB", "A B", "CD", "CD", "CD"])
    assert len(g) == 1 and g[0].tier == "safe" and g[0].canonical == "AB"


def test_company_form_abbreviations_are_safe():
    g = find_variants("取引先", ["トヨタ(株)", "トヨタ株式会社", "トヨタ㈱", "ホンダ株式会社", "ホンダ株式会社"])
    assert g[0].tier == "safe" and g[0].canonical == "トヨタ株式会社"


def test_old_kanji_are_safe():
    g = find_variants("設置主体", ["國立", "国立", "国立", "市立", "市立"])
    assert g[0].tier == "safe" and g[0].canonical == "国立" and "旧字体と新字体" in g[0].reasons


def test_guideline_okurigana_example_is_a_proposal():
    # the rule text's own example: 取組済 / 取り組み済み / 取組み済
    g = find_variants("回答", ["取組済", "取り組み済み", "取組み済", "検討中", "検討中", "取組済"])
    assert len(g) == 1 and g[0].tier == "review" and g[0].canonical == "取組済"
    assert "送り仮名の違い" in g[0].reasons


def test_different_words_are_not_merged():
    assert find_variants("動作", ["落ちる", "落とす", "落ちる", "落とす"]) == []
    assert find_variants("回答", ["入る", "入れる", "入る", "入れる"]) == []
    assert find_variants("回答", ["はい", "いいえ", "はい", "いいえ"]) == []


def test_kana_case_long_vowel_are_proposals():
    assert find_variants("回答", ["はい", "ハイ", "はい", "いいえ"])[0].tier == "review"
    assert find_variants("機器", ["サーバー", "サーバ", "サーバー", "PC"])[0].tier == "review"
    assert find_variants("種別", ["abc", "ABC", "abc", "xyz"])[0].tier == "review"


def test_free_text_and_unique_columns_are_left_alone():
    assert find_variants("氏名", ["山田 太郎", "山田太郎", "山田太郎"]) == []
    assert find_variants("備考", ["ＡＢ", "AB", "AB"]) == []
    uniq = [f"事業所{i}" for i in range(30)] + ["事業所0 ", "事業所０"]
    assert find_variants("事業所", uniq) == []  # not an answer-like column (almost all distinct)


def test_diagnose_reports_and_fix_applies_only_safe(make_xlsx, tmp_path):
    rows = [["部署", "回答"], ["A", "取組済"], ["B", "取り組み済み"], ["C", "ＡＢ"], ["D", "AB"], ["E", "検討中"], ["F", "取組済"], ["G", "AB"]]
    p = make_xlsx(rows)
    d = diagnose(p)
    l24 = [i for i in d.issues if i.rule == "L2-04"]
    assert len(l24) == 2 and {i.autofix for i in l24} == {True, False}
    r = fix(p, tmp_path / "o")
    out = [list(x) for x in load_workbook(r.xlsx).worksheets[0].iter_rows(values_only=True)]
    vals = [x[1] for x in out[1:]]
    assert vals.count("AB") == 3 and "ＡＢ" not in vals          # safe: applied
    assert "取り組み済み" in vals                                  # review: left, flagged
    assert any(w.rule == "L2-04" for w in r.warnings)
    assert any(c.rule == "L2-04" and c.before == "ＡＢ" and c.after == "AB" for c in r.changes)


def test_fix_variants_all_applies_proposals_and_score_recovers(make_xlsx, tmp_path):
    rows = [["部署", "回答"], ["A", "取組済"], ["B", "取り組み済み"], ["C", "取組み済"], ["D", "検討中"], ["E", "取組済"]]
    p = make_xlsx(rows)
    before = score(diagnose(p)).levels[2].score
    safe = fix(p, tmp_path / "s")
    assert score(diagnose(safe.xlsx)).levels[2].score < 100          # proposal still open
    allr = fix(p, tmp_path / "a", variants="all")
    after = score(diagnose(allr.xlsx))
    assert after.levels[2].score == 100 and before < 100
    out = [list(x) for x in load_workbook(allr.xlsx).worksheets[0].iter_rows(values_only=True)]
    assert [x[1] for x in out[1:]] == ["取組済", "取組済", "取組済", "検討中", "取組済"]


def test_variants_off(make_xlsx, tmp_path):
    p = make_xlsx([["部署", "回答"], ["A", "ＡＢ"], ["B", "AB"], ["C", "AB"], ["D", "CD"]])
    r = fix(p, tmp_path / "o", variants="off")
    assert not [c for c in r.changes if c.rule == "L2-04"]


def test_prefecture_column_is_not_touched_by_variants(make_xlsx, tmp_path):
    p = make_xlsx([["都道府県", "人口(人)"], ["東京", 1], ["東京都", 2], ["大阪", 3], ["大阪府", 4]])
    r = fix(p, tmp_path / "o")
    assert not [c for c in r.changes if c.rule == "L2-04"]

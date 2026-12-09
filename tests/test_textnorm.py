import pytest

from kami_excel.textnorm import (
    fix_spacing, parse_number_text, prefecture_official, replace_platform_chars, spacing_problems, wareki_to_seireki,
)


@pytest.mark.parametrize("s,v,unit,note", [
    ("１,２３４", 1234, "", ""), ("▲50", -50, "", ""), ("△1,200円", -1200, "円", ""), ("12.5%", 12.5, "%", ""),
    ("123※1", 123, "", "※1"), ("¥3,000", 3000, "円", ""), ("1 234", 1234, "", ""), ("１５．２％", 15.2, "%", ""),
])
def test_parse_number(s, v, unit, note):
    p = parse_number_text(s)
    assert (p.value, p.unit, p.note) == (v, unit, note)


@pytest.mark.parametrize("s", ["X", "***", "abc", "1,200(300)", "※1", "1万2千", "2023-10-01"])
def test_not_a_single_number(s):
    assert parse_number_text(s) is None


@pytest.mark.parametrize("s,out", [
    ("令和5年", "2023年"), ("令和元年", "2019年"), ("平成30年度", "2018年度"), ("R5.4.1", "2023-04-01"),
    ("H31.4.30", "2019-04-30"), ("令和元年5月", "2019-05"), ("昭和64年1月7日", "1989-01-07"), ("Ｒ５年度", "2023年度"),
])
def test_wareki(s, out):
    assert wareki_to_seireki(s) == out


def test_wareki_rejects_text():
    assert wareki_to_seireki("令和5年調査") is None and wareki_to_seireki("R5.13.1") is None


def test_spacing():
    assert fix_spacing("伊 勢 市") == "伊勢市"
    assert fix_spacing("鎮痛剤\nA-1") == "鎮痛剤A-1"
    assert fix_spacing("Total\nPopulation") == "Total Population"
    assert fix_spacing("山田 太郎") == "山田 太郎"
    assert spacing_problems("山田 太郎") == []
    assert spacing_problems("津 市") == ["均等割付の空白"]
    assert fix_spacing("（再　掲）") == "（再掲）"
    assert fix_spacing("山田　太郎") == "山田 太郎"


def test_platform_chars():
    assert replace_platform_chars("①㈱㍻㎡Ⅱ") == "(1)(株)平成m2II"


def test_prefectures():
    assert prefecture_official("東京") == "東京都" and prefecture_official("北海道") == "北海道"
    assert prefecture_official("京都") == "京都府" and prefecture_official("東京市") is None

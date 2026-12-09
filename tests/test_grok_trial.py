"""docs/grok-trial: what happened when a Grok Bot followed skills/kami-excel/SKILL.md on ten plain-Japanese requests.
The inputs are the invented files committed under docs/grok-trial/inputs (regenerate with make_inputs.py)."""
import hashlib
import shutil
from pathlib import Path

import openpyxl
import pytest

from kami_excel import diagnose, fix, merge_files, score
from kami_excel.cli import main

IN = Path(__file__).resolve().parents[1] / "docs" / "grok-trial" / "inputs"
pytestmark = pytest.mark.skipif(not IN.exists(), reason="trial inputs not present")


def _rows(path, sheet=None):
    wb = openpyxl.load_workbook(path)
    ws = wb[sheet] if sheet else wb.worksheets[0]
    return [list(r) for r in ws.iter_rows(values_only=True)]


def test_c01_demo_is_fixed_and_original_untouched(tmp_path):
    src = IN / "01_kami_demo.xlsx"
    before = hashlib.md5(src.read_bytes()).hexdigest()
    r = fix(src, tmp_path)
    assert score(diagnose(r.xlsx)).levels[1].score >= 95
    assert hashlib.md5(src.read_bytes()).hexdigest() == before


def test_c02_drop_hidden_removes_hidden_rows_and_columns_together(tmp_path):
    r = fix(IN / "02_hidden_wide.xlsx", tmp_path, drop_hidden=True, melt=False)
    rows = _rows(r.xlsx, "人口")
    assert rows[0] == ["地区", "2021年度", "2022年度", "2023年度"]      # hidden column E (メモ) is gone too
    assert "見本村" not in [x[0] for x in rows]                          # hidden row is gone
    assert any(w.rule == "L1-13" for w in r.warnings)


def test_c03_variants_all_applies_every_proposal_not_just_the_one_the_user_confirmed(tmp_path):
    safe = fix(IN / "03_survey.xlsx", tmp_path / "safe")
    assert {x[1] for x in _rows(safe.xlsx)[1:]} >= {"取組済", "取り組み済み", "取組み済"}       # untouched by default
    allv = fix(IN / "03_survey.xlsx", tmp_path / "all", variants="all")
    rows = _rows(allv.xlsx)[1:]
    assert {x[1] for x in rows} == {"取組済", "検討中", "未着手"}
    assert {x[2] for x in rows} == {"はい", "いいえ"}      # ハイ -> はい was never confirmed by the user, but --variants all applies it


def test_c04_totals_with_a_range_error_are_not_separated_and_are_reported(tmp_path):
    r = fix(IN / "04_totals.xlsx", tmp_path, totals="separate")
    assert openpyxl.load_workbook(r.xlsx).sheetnames == ["部署別"]
    assert any(w.rule == "K-02" and "61" in w.action and "104" in w.action for w in r.warnings)


def test_c05_merge_reports_the_table_it_could_not_merge(tmp_path):
    r = merge_files([IN / f"05_year_{y}.xlsx" for y in (2021, 2022, 2023)], tmp_path)
    assert (r.groups, r.unmerged) == (1, 1)
    assert len(_rows(r.xlsx, "結合")) == 1 + 6


def test_c06_xls_is_read_and_formulas_are_not_judged(tmp_path):
    d = diagnose(IN / "06_old.xls")
    assert "L2-06" not in d.evaluated
    assert fix(IN / "06_old.xls", tmp_path).xlsx.exists()


def test_c08_a_form_sheet_is_reported_as_out_of_scope_instead_of_scored_as_improved(tmp_path, capsys):
    r = fix(IN / "07_form_hogan.xlsx", tmp_path)
    assert [w for w in r.warnings if "表として読み取れる部分が見つからず" in w.action]
    assert score(diagnose(r.xlsx)).levels[2].score is None
    assert main(["score", str(IN / "07_form_hogan.xlsx"), "--compare", "-o", str(tmp_path / "s")]) == 0
    assert "点数が上がったとは言えません" in capsys.readouterr().out
    assert main(["explain", str(IN / "07_form_hogan.xlsx")]) == 0
    out = capsys.readouterr().out
    assert "None" not in out and "レベル2 100→-" in out


@pytest.mark.parametrize("name", ["08_binary.xlsb"])
def test_c09_unreadable_formats_exit_2_and_write_nothing(tmp_path, name, capsys):
    assert main(["fix", str(IN / name), "-o", str(tmp_path / "o")]) == 2
    assert not (tmp_path / "o").exists()


def test_c09_corrupt_or_encrypted_xlsx_is_a_plain_message_not_a_traceback(tmp_path, capsys):
    bad = tmp_path / "bad.xlsx"
    bad.write_bytes(b"not a zip")
    assert main(["fix", str(bad), "-o", str(tmp_path / "o")]) == 2
    assert "開けませんでした" in capsys.readouterr().err
    assert main(["diagnose", str(bad)]) == 0       # diagnose still reports L1-01 instead of crashing
    d = diagnose(bad)
    assert "L1-01" in d.failed()


def test_c07_c10_originals_are_never_overwritten(tmp_path):
    work = tmp_path / "work.xlsx"
    shutil.copy(IN / "01_kami_demo.xlsx", work)
    h = hashlib.md5(work.read_bytes()).hexdigest()
    main(["fix", str(work), "-o", str(tmp_path / "o")])
    main(["score", str(work), "--compare", "--variants", "all", "-o", str(tmp_path / "s")])
    assert hashlib.md5(work.read_bytes()).hexdigest() == h

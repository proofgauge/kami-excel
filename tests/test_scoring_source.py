"""Exercise the offline comparator with small synthetic scoring tables."""

import csv

import pytest

from scripts import check_scoring


@pytest.fixture()
def table(tmp_path, monkeypatch):
    expected = {"L1-01": ("1", "FATAL", "強制0点"), "L3-05": ("3", "MAJOR", "-10")}
    monkeypatch.setattr(check_scoring, "expected_scores", lambda: expected)
    path = tmp_path / "table.csv"

    def write(*rows):
        with path.open("w", encoding="utf-8-sig", newline="") as out:
            writer = csv.writer(out)
            writer.writerow(check_scoring.HEADER)
            writer.writerows(rows)
        return str(path)

    return write


FATAL = ("L1-01", "First", "1", "FATAL", "強制0点")
MAJOR = ("L3-05", "Name, with comma", "3", "MAJOR", "-10")


def test_rule_set_and_deductions():
    scores = check_scoring.expected_scores()
    assert len(scores) == 30
    assert scores["L1-01"] == FATAL[2:]
    assert scores["L3-05"] == MAJOR[2:]
    assert scores["L2-04"] == ("2", "CRITICAL", "-40")
    assert "K-01" not in scores and "K-02" not in scores


def test_bom_and_reordered_rows(table, capsys):
    assert check_scoring.main([table(MAJOR, FATAL)]) == 0
    assert "Matched 2" in capsys.readouterr().out


@pytest.mark.parametrize("column,value", [(2, "2"), (3, "MINOR"), (4, "-5"), (4, "10")])
def test_changed_score(table, capsys, column, value):
    row = list(MAJOR)
    row[column] = value
    assert check_scoring.main([table(FATAL, row)]) == 1
    assert "L3-05" in capsys.readouterr().err


def test_duplicate_missing_extra(table, capsys):
    assert check_scoring.main([table(FATAL, FATAL, ["X", *MAJOR[1:]])]) == 1
    err = capsys.readouterr().err
    assert "missing" in err and "duplicate" in err and "unexpected" in err


def test_malformed_table_is_not_a_match(table, tmp_path):
    assert check_scoring.main([table(["short", "row"])]) == 2
    assert check_scoring.main([str(tmp_path / "missing.csv")]) == 2
    bad = tmp_path / "incomplete.csv"
    bad.write_bytes(b"unexpected\n")
    assert check_scoring.main([str(bad)]) == 2

"""Check the JSON comparator without downloading or bundling third-party files."""

import json

import pytest

from scripts import check_rule_quotes as tool


@pytest.fixture()
def rules(tmp_path):
    path = tmp_path / "rules.json"

    def write(rows):
        path.write_text(json.dumps(rows, ensure_ascii=False), encoding="utf-8-sig")
        return path

    rows = [
        {"id": r.id, "level": f"Level{r.level}", "description": r.citations[0].quote}
        for r in tool.RULES.values()
        if r.level
    ]
    return rows, write


def test_order_bom_and_compatibility_characters(rules, capsys):
    rows, write = rules
    rows[0]["description"] = (
        " \n" + rows[0]["description"].replace("Excel", "Ｅｘｃｅｌ") + "\t"
    )
    assert tool.main([str(write(rows[::-1])), "--json"]) == 0
    assert json.loads(capsys.readouterr().out) == {
        "matched": 30,
        "expected": 30,
        "issues": {},
    }


def test_missing_character_is_reported_without_silently_repairing_text(rules, capsys):
    rows, write = rules
    entry = next(r for r in rows if r["id"] == "L3-05")
    entry["description"] = entry["description"].replace("準拠する", "準する")
    assert tool.main([str(write(rows)), "--json"]) == 1
    report = json.loads(capsys.readouterr().out)
    assert report["matched"] == 29
    assert report["issues"] == {"L3-05": ["quote"]}


def test_extra_duplicate_level_and_missing_are_distinct(rules):
    rows, write = rules
    missing = rows.pop()["id"]
    rows[0]["level"] = "Level9"
    rows.extend([rows[1], dict(rows[2], id="L9-99")])
    result = tool.compare(write(rows))
    assert result["matched"] == 27
    assert result["issues"] == {
        rows[0]["id"]: ["level"],
        rows[1]["id"]: ["duplicate"],
        missing: ["missing"],
        "L9-99": ["unexpected"],
    }


@pytest.mark.parametrize(
    "content",
    [
        b"no",
        b"{}",
        b"\xff",
        b"[false]",
        b'[{"description":0}]',
        b'[{"id":"L1-01","id":"L1-02","description":"data","level":"Level1"}]',
        b'[{"id":"hidden-example","description":"data","level":"Level1"}]',
    ],
)
def test_invalid_records_never_echo_local_content(content, tmp_path, capsys):
    path = tmp_path / "hidden-example"
    path.write_bytes(content)
    assert tool.main([str(path), "--json"]) == 2
    result = capsys.readouterr()
    assert result.out == "" and "hidden-example" not in result.err


def test_read_limit_and_missing_file(rules, monkeypatch, tmp_path):
    rows, write = rules
    monkeypatch.setattr(tool, "MAX_BYTES", 16)
    assert tool.main([str(write(rows))]) == 2
    assert tool.main([str(tmp_path / "unknown")]) == 2

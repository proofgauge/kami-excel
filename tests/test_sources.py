"""Every citation quote must really appear on the cited PDF page.

The PDFs are not redistributed (refs/ is gitignored).  Run
`python scripts/fetch_refs.py` once to download them; otherwise this test is skipped.
"""
import json
import re
import unicodedata
from pathlib import Path

import pytest

from kami_excel.rules import RULES

PAGES = Path(__file__).resolve().parents[1] / "refs" / "pages.json"
RADICALS = {"⻄": "西", "⻩": "黄", "⻘": "青", "⻑": "長"}


def norm(s: str) -> str:
    s = unicodedata.normalize("NFKC", s)
    for k, v in RADICALS.items():
        s = s.replace(k, v)
    return re.sub(r"\s+", "", s)


def test_all_rules_have_citations():
    assert len([r for r in RULES.values() if r.level]) == 30  # L1-01 … L3-09
    assert {r.id for r in RULES.values() if not r.level} == {"K-01", "K-02"}  # advisory, never scored
    for r in RULES.values():
        assert r.citations and r.citations[0].source == "gyousei2026"


def document(key: str) -> list[str]:
    pages = json.loads(PAGES.read_text(encoding="utf-8")) if PAGES.exists() else {}
    if key not in pages:
        pytest.skip(f"{key} unavailable (python scripts/fetch_refs.py)")
    assert pages[key], f"No pages in {key}"
    return pages[key]


@pytest.mark.parametrize("key,source", [("gyousei", "gyousei2026"), ("soumu", "soumu2020")])
def test_quotes_found_on_cited_pages(key, source):
    doc = document(key)
    citations = [(r.id, c) for r in RULES.values() for c in r.citations if c.source == source]
    assert citations
    for rule, c in citations:
        assert 1 <= c.page <= len(doc), (rule, source, c.page)
        assert norm(c.quote) in norm(doc[c.page - 1]), (rule, source, c.page)


def test_old_kanji_table_matches_joyo_kanji_hyo():
    """Each old form must be listed beside its modern form in the official table."""
    from kami_excel.kyujitai import OLD_TO_NEW
    pages = document("joyo")
    text = re.sub(r"\s+", "", "".join(pages).replace("\x0c", ""))
    assert len(OLD_TO_NEW) > 250
    missing = [(o, n) for o, n in OLD_TO_NEW.items() if f"{n}({o}" not in text]
    assert not missing, missing[:10]


def test_partial_fetch_keeps_available_sources(tmp_path, monkeypatch, capsys):
    from scripts import fetch_refs

    monkeypatch.setattr(fetch_refs, "REFS", tmp_path)
    (tmp_path / "pages.json").write_text('{"gyousei":["outdated"]}', encoding="utf-8")

    def fake_get(key, url, work):
        if key == "gyousei":
            raise OSError("unavailable")
        return [key, "", "p.3"]

    monkeypatch.setattr(fetch_refs, "get_pages", fake_get)
    assert fetch_refs.main() == 1
    assert "gyousei" in capsys.readouterr().err
    data = json.loads((tmp_path / "pages.json").read_text(encoding="utf-8"))
    assert set(data) == {"soumu", "joyo"}
    assert data["joyo"][2] == "p.3"


def test_page_index_keeps_blank_pages(monkeypatch):
    from types import SimpleNamespace

    from scripts import fetch_refs

    monkeypatch.setattr(fetch_refs.subprocess, "run", lambda *a, **k: SimpleNamespace(
        stdout="１\f\f３\f".encode("utf-8")))
    assert fetch_refs.extract(Path("dummy.pdf")) == ["1", "", "3"]

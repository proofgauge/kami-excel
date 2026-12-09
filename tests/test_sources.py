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


@pytest.mark.skipif(not PAGES.exists(), reason="refs/ not downloaded (python scripts/fetch_refs.py)")
def test_quotes_found_on_cited_pages():
    pages = json.loads(PAGES.read_text(encoding="utf-8"))
    for r in RULES.values():
        for c in r.citations:
            doc = pages["gyousei" if c.source == "gyousei2026" else "soumu"]
            assert norm(c.quote) in norm(doc[c.page - 1]), (r.id, c.source, c.page)


@pytest.mark.skipif(not PAGES.exists(), reason="refs/ not downloaded (python scripts/fetch_refs.py)")
def test_old_kanji_table_matches_joyo_kanji_hyo():
    """Every 旧字体→新字体 pair must appear as 「新(旧)」 in 常用漢字表 (平成22年内閣告示第2号) 本表."""
    from kami_excel.kyujitai import OLD_TO_NEW
    pages = json.loads(PAGES.read_text(encoding="utf-8"))
    if "joyo" not in pages:
        pytest.skip("run scripts/fetch_refs.py again to fetch the 常用漢字表")
    text = re.sub(r"\s+", "", "".join(pages["joyo"]).replace("\x0c", ""))
    # the PDF text is NFKC-normalised by fetch_refs, which would fold some old forms; compare on the raw table instead
    assert len(OLD_TO_NEW) > 250
    missing = [(o, n) for o, n in OLD_TO_NEW.items() if f"{n}({o}" not in text]
    assert not missing, missing[:10]

"""Check local Harunobu JSON descriptions against the cited text of scored rules."""

from __future__ import annotations

import argparse
import json
import re
import sys
import unicodedata
from pathlib import Path

from kami_excel.rules import RULES

MAX_BYTES = 4 * 1024 * 1024


def normalize(text: str) -> str:
    return re.sub(r"\s+", "", unicodedata.normalize("NFKC", text))


def unique_fields(pairs: list[tuple[str, object]]) -> dict:
    fields = {}
    for key, value in pairs:
        if key in fields:
            raise ValueError("duplicate JSON field")
        fields[key] = value
    return fields


def compare(path: Path) -> dict:
    """Return IDs and mismatch categories only. Never include source text."""
    with path.open("rb") as stream:
        raw = stream.read(MAX_BYTES + 1)
    if len(raw) > MAX_BYTES:
        raise ValueError("file too large")
    rows = json.loads(raw.decode("utf-8-sig"), object_pairs_hook=unique_fields)
    if not isinstance(rows, list):
        raise TypeError("expected a list of records")

    expected = {r.id: r for r in RULES.values() if r.level}
    seen = set()
    issues: dict[str, set[str]] = {}
    for row in rows:
        if not isinstance(row, dict) or any(
            not isinstance(row.get(k), str) or not row[k].strip()
            for k in ("id", "description", "level")
        ):
            raise ValueError("each record needs an ID, level and description")
        key = row["id"]
        if not re.fullmatch(r"L[0-9]+-[0-9]{2}", key):
            raise ValueError("invalid rule ID")
        if key in seen:
            issues.setdefault(key, set()).add("duplicate")
        seen.add(key)
        rule = expected.get(key)
        if rule is None:
            issues.setdefault(key, set()).add("unexpected")
            continue
        if row["level"] != f"Level{rule.level}":
            issues.setdefault(key, set()).add("level")
        text = normalize(row["description"])
        quotes = [
            normalize(c.quote) for c in rule.citations if c.source == "gyousei2026"
        ]
        if not quotes or any(not quote or quote not in text for quote in quotes):
            issues.setdefault(key, set()).add("quote")
    for key in expected.keys() - seen:
        issues[key] = {"missing"}
    return {
        "expected": len(expected),
        "matched": len(expected.keys() - issues.keys()),
        "issues": {key: sorted(codes) for key, codes in sorted(issues.items())},
    }


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("rules", type=Path, help="local machine-readability-rules.json")
    parser.add_argument(
        "--json", action="store_true", help="print a machine-readable summary"
    )
    args = parser.parse_args(argv)
    try:
        result = compare(args.rules)
    except (OSError, TypeError, ValueError, RecursionError):
        print(
            "Expected a readable UTF-8 rule array up to 4 MiB with unique fields.",
            file=sys.stderr,
        )
        return 2
    if args.json:
        print(json.dumps(result, indent=2))
    else:
        print(
            f"Matched {result['matched']} of {result['expected']} scored rules in the JSON."
        )
        for key, reasons in result["issues"].items():
            print(f"{key}  {', '.join(reasons)}")
    return int(bool(result["issues"]))


if __name__ == "__main__":
    sys.exit(main())

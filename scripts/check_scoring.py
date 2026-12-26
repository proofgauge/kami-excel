"""Compare a local copy of the public Harunobu CSV with kami's scoring metadata."""

from __future__ import annotations

import argparse
import csv
import sys
from pathlib import Path

from kami_excel.rules import DEDUCTIONS, RULES

HEADER = ["ルールID", "ルール名", "レベル", "重大度", "違反時の減点幅"]


def expected_scores() -> dict[str, tuple[str, str, str]]:
    scores = {}
    for rule in RULES.values():
        if not rule.level:  # K-01 and K-02 are advisory only.
            continue
        points = (
            "強制0点"
            if rule.severity == "FATAL"
            else str(-DEDUCTIONS[rule.severity, rule.level])
        )
        scores[rule.id] = (str(rule.level), rule.severity, points)
    return scores


def compare(path: Path) -> list[str]:
    expected = expected_scores()
    errors = []
    seen = set()
    with path.open(encoding="utf-8-sig", newline="") as stream:
        rows = csv.reader(stream, strict=True)
        if next(rows, None) != HEADER:
            raise ValueError("unexpected scoring table header")
        for row in rows:
            if not row:
                continue
            if len(row) != len(HEADER) or not row[0].strip():
                raise ValueError(f"invalid row ending on line {rows.line_num}")
            rule_id, _, *values = row
            if rule_id in seen:
                errors.append(f"{rule_id}: duplicate ID")
            elif rule_id not in expected:
                errors.append(f"{rule_id}: unexpected ID")
            elif tuple(values) != expected[rule_id]:
                errors.append(
                    f"{rule_id}: CSV {tuple(values)!r} differs from kami {expected[rule_id]!r}"
                )
            seen.add(rule_id)
    errors.extend(f"{key}: missing ID" for key in sorted(expected.keys() - seen))
    return errors


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("table", type=Path, help="path to rule_scoring_table.csv")
    args = parser.parse_args(argv)
    try:
        errors = compare(args.table)
    except (OSError, ValueError, csv.Error) as exc:
        print(f"Cannot read scoring table: {exc}", file=sys.stderr)
        return 2
    if errors:
        print("\n".join(errors), file=sys.stderr)
        return 1
    print(
        f"Matched {len(expected_scores())} scoring rules (ID, level, severity, deduction)."
    )
    return 0


if __name__ == "__main__":
    sys.exit(main())

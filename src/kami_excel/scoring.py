"""Scores computed with the formula Harunobu publishes in docs/guides/scoring.md:

  * a rule that cannot be evaluated (no target data / wrong file type / not implemented) is excluded
  * any failed FATAL rule forces that level to 0
  * otherwise level score = max(0, 100 - sum of fixed deductions of failed rules)
    (CRITICAL/MAJOR/MINOR = 10/5/2 at L1, 40/30/10 at L2, 15/10/5 at L3)

Only the formula and severities are taken from Harunobu's published docs; the
detection logic in kami is independent, so a kami score is *not* a Harunobu score.
"""
from __future__ import annotations

from dataclasses import dataclass

from .checks import Diagnosis
from .rules import DEDUCTIONS, RULES, SOUMU_ITEMS


@dataclass
class LevelScore:
    level: int
    score: int | None
    evaluated: list[str]
    failed: list[str]


@dataclass
class Score:
    levels: dict[int, LevelScore]
    soumu_passed: int
    soumu_evaluated: int
    soumu_rows: list[tuple[str, str, str, str]]  # item, title, rule, status

    def as_dict(self):
        return {
            "levels": {f"L{k}": {"score": v.score, "evaluated": v.evaluated, "failed": v.failed} for k, v in self.levels.items()},
            "soumu_checklist": {"passed": self.soumu_passed, "evaluated": self.soumu_evaluated,
                                "items": [dict(zip(("item", "title", "rule", "status"), r)) for r in self.soumu_rows]},
        }


def score(diag: Diagnosis) -> Score:
    failed = diag.failed()
    levels = {}
    for lv in (1, 2, 3):
        ev = sorted(r for r in diag.evaluated if RULES[r].level == lv and RULES[r].implemented)
        fl = sorted(r for r in ev if r in failed)
        if not ev:
            levels[lv] = LevelScore(lv, None, ev, fl)
            continue
        if any(RULES[r].severity == "FATAL" for r in fl):
            s = 0
        else:
            s = max(0, 100 - sum(DEDUCTIONS[(RULES[r].severity, lv)] for r in fl))
        levels[lv] = LevelScore(lv, s, ev, fl)
    rows, passed, evaluated = [], 0, 0
    for item, title, rid in SOUMU_ITEMS:
        if rid in diag.evaluated and RULES[rid].implemented:
            evaluated += 1
            ok = rid not in failed
            passed += ok
            status = "OK" if ok else "NG"
        else:
            status = "対象外"
        rows.append((item, title, rid, status))
    return Score(levels, passed, evaluated, rows)

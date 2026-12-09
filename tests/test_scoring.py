from kami_excel.checks import Diagnosis, Issue
from kami_excel.scoring import score


def D(evaluated, failed):
    d = Diagnosis("x", "xlsx")
    d.evaluated = set(evaluated)
    d.issues = [Issue(r, "s", "", "m") for r in failed]
    return d


def test_harunobu_formula_example():
    # scoring.md example: one CRITICAL + one MINOR at L1 -> 88
    s = score(D(["L1-03", "L1-09", "L1-05"], ["L1-03", "L1-09"]))
    assert s.levels[1].score == 88


def test_fatal_forces_zero():
    assert score(D(["L2-01", "L2-06"], ["L2-01"])).levels[2].score == 0


def test_level2_deduction():
    assert score(D(["L2-01", "L2-06"], ["L2-06"])).levels[2].score == 70


def test_not_evaluated_level_is_none():
    assert score(D(["L1-01"], [])).levels[3].score is None


def test_unimplemented_rules_never_count():
    s = score(D(["L3-02", "L3-01"], ["L3-02"]))
    assert "L3-02" not in s.levels[3].evaluated and s.levels[3].score == 100

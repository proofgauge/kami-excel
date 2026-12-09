"""Total / subtotal rows and columns, and 合計範囲漏れ (a total that does not equal the sum of its parts).

Not a rule of the published guideline: the guideline neither requires nor forbids total rows (its own corrected
examples keep a 合計 row).  This is an advisory check (K-01 / K-02): a total mixed into the detail rows is counted
again by any later sum or pivot, and a total that does not match its parts is a data error worth a human look.

Detection = label pattern + the values themselves (does the row/column really equal the sum of something nearby?).
Original implementation.
"""
from __future__ import annotations

import re
import unicodedata
from dataclasses import dataclass, field

from .textnorm import SPECIAL_ONLY, parse_number_text

_END = re.compile(r"(総?合計|総計|小計|総数|総額|全体計)$")
_EXACT = re.compile(r"^(計|総合計|合計|全国|全体|全域|総計|総数|Total|TOTAL|Subtotal)$")
_QUAL = re.compile(r"^(男性?|女性?|男女|.{1,6}[県市区町村府都道])計$")
_WEAK = re.compile(r"^(全国|全体|全域)$")
_SKIP = re.compile(r"再掲|うち|内訳|内数")


def is_total_label(s) -> bool:
    if not isinstance(s, str):
        return False
    t = re.sub(r"[\s\u3000]+", "", unicodedata.normalize("NFKC", s))
    if not t or _SKIP.search(t):
        return False
    return bool(_END.search(t) or _EXACT.match(t) or _QUAL.match(t))


def num_of(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    if isinstance(v, str):
        if SPECIAL_ONLY.match(v.strip()):
            return None
        p = parse_number_text(v)
        if p is not None and not isinstance(p.value, bool):
            return float(p.value)
    return None


@dataclass
class TotalFinding:
    kind: str  # "row" | "col"
    index: int  # row index / column index in the grid
    label: str
    status: str  # "verified" | "mismatch" | "unverified"
    detail: str = ""
    mismatches: list[tuple[int, float, float]] = field(default_factory=list)  # (other index, stated, expected)
    parts: tuple[int, ...] = ()  # row/column indices that make up the total (verified only)
    omitted: tuple[int, ...] = ()  # rows that the stated total seems to leave out (range omission)


def _close(a: float, b: float, n_terms: int) -> bool:
    if a == b:
        return True
    integer = float(a).is_integer() and float(b).is_integer()
    tol = max(1.0, n_terms * 0.5) if integer and abs(a) >= 100 else 0.01 * max(1, n_terms)
    return abs(a - b) <= tol


def _omitted_rows(nums, numeric_cols, i, cands):
    """The stated total equals the sum of a *proper contiguous sub-range* of the rows above/below
    (the signature of a SUM() range that stops one row short or starts one row late)."""
    for name in ("above_block", "below_block"):
        idxs = [k for k in cands[name] if any(nums[k][j] is not None for j in numeric_cols)]
        if len(idxs) < 3:
            continue
        for j in numeric_cols:
            a = nums[i][j]
            if a is None or a == 0 or any(nums[k][j] is None for k in idxs):
                continue
            full = sum(nums[k][j] for k in idxs)
            if _close(a, full, len(idxs)):
                continue
            best = None
            for s0 in range(len(idxs)):
                for e0 in range(s0 + 2, len(idxs) + 1):
                    if e0 - s0 == len(idxs):
                        continue
                    if _close(a, sum(nums[k][j] for k in idxs[s0:e0]), e0 - s0):
                        om = idxs[:s0] + idxs[e0:]
                        if best is None or len(om) < len(best):
                            best = om
            if best:
                return j, a, full, best
    return None


def analyze_totals(headers: list[str], rows: list[list]) -> list[TotalFinding]:
    out: list[TotalFinding] = []
    if len(rows) < 2 or not headers:
        return out
    nums = [[num_of(v) for v in r] for r in rows]
    ncol = len(headers)
    numeric_cols = [j for j in range(ncol)
                    if sum(1 for r in nums if r[j] is not None) >= max(2, int(len(rows) * 0.5))]
    first_num = min(numeric_cols) if numeric_cols else ncol
    # ---- rows
    total_rows = []
    for i, r in enumerate(rows):
        lab = next((str(v) for v in r[:max(first_num, 1)] if is_total_label(v)), None)
        if lab is not None and sum(1 for x in nums[i] if x is not None) >= 1:
            total_rows.append((i, lab))
    tr_idx = [i for i, _ in total_rows]
    for i, lab in total_rows:
        weak = bool(_WEAK.match(re.sub(r"[\s\u3000]+", "", unicodedata.normalize("NFKC", lab))))
        others = [k for k in range(len(rows)) if k not in tr_idx]
        prev_t = max([t for t in tr_idx if t < i], default=-1)
        next_t = min([t for t in tr_idx if t > i], default=len(rows))
        cands = {
            "above_block": list(range(prev_t + 1, i)),
            "below_block": list(range(i + 1, next_t)),
            "all_detail": others,
            "subtotals": [t for t in tr_idx if t != i],
        }
        best = None
        for name, idxs in cands.items():
            idxs = [k for k in idxs if any(nums[k][j] is not None for j in numeric_cols)]
            if len(idxs) < 2:
                continue
            ok, bad = [], []
            for j in numeric_cols:
                a = nums[i][j]
                parts = [nums[k][j] for k in idxs if nums[k][j] is not None]
                if a is None or len(parts) < 2:
                    continue
                (ok if _close(a, sum(parts), len(parts)) else bad).append((j, a, sum(parts)))
            if ok and (best is None or len(ok) > len(best[1])):
                best = (name, ok, bad, tuple(idxs))
        if best is None and not weak:
            om = _omitted_rows(nums, numeric_cols, i, cands)
            if om is not None:
                j, a, full, omitted = om
                out.append(TotalFinding("row", i, lab, "mismatch", "", [(j, a, full)], (), tuple(omitted)))
                continue
        if weak and (best is None or best[2]):
            continue  # 「全国」などは内訳が表にすべて載っているとは限らないので、足して合うときだけ合計とみなす
        if best is None:
            out.append(TotalFinding("row", i, lab, "unverified", "内訳の和と一致する範囲を確認できませんでした"))
        elif best[2]:
            out.append(TotalFinding("row", i, lab, "mismatch", "", [(j, a, e) for j, a, e in best[2]], best[3]))
        else:
            out.append(TotalFinding("row", i, lab, "verified", "", [], best[3]))
    # ---- columns
    total_cols = [j for j in numeric_cols if is_total_label(re.sub(r"[(（][^)）]*[)）]$", "", re.split(r"[_/]", headers[j])[-1]) if headers[j] else False)]
    for j in total_cols:
        right, left = [], []
        k = j + 1
        while k in numeric_cols and k not in total_cols:
            right.append(k)
            k += 1
        k = j - 1
        while k in numeric_cols and k not in total_cols:
            left.append(k)
            k -= 1
        best = None
        cand = [("right", right[:n]) for n in range(2, len(right) + 1)] + \
               [("left", left[:n][::-1]) for n in range(2, len(left) + 1)]
        for name, parts in cand:
            ok, bad = 0, []
            for i, r in enumerate(nums):
                if i in tr_idx or r[j] is None:
                    continue
                ps = [r[p] for p in parts if r[p] is not None]
                if len(ps) < len(parts):
                    continue
                if _close(r[j], sum(ps), len(ps)):
                    ok += 1
                else:
                    bad.append((i, r[j], sum(ps)))
            tot = ok + len(bad)
            if tot and ok / tot >= 0.6 and (best is None or ok > best[1]):
                best = (name, ok, bad, tuple(parts))
        lab = headers[j]
        if best is None:
            out.append(TotalFinding("col", j, lab, "unverified", "内訳の列の和と一致しませんでした"))
        elif best[2]:
            out.append(TotalFinding("col", j, lab, "mismatch", "", best[2], best[3]))
        else:
            out.append(TotalFinding("col", j, lab, "verified", "", [], best[3]))
    return out

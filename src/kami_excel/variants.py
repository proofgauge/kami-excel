"""L2-04 表記ゆれ: find variant spellings of the same answer inside one column.

Rule text (行政データにおける機械可読性に関するルール p.21):
  「選択肢回答は数値コード(「1」、「2」等)または表記揺れのない統一された文字列(「取組済」、「検討中」等)のいずれかで
  一貫して表記し、データ連携と自動処理を可能にすること。」

Two tiers, because "same spelling" is sometimes a judgement:

  safe    differences that never change the meaning: full/half width, spaces, 旧字体 (常用漢字表の対応表),
          法人格の略記 (株式会社/(株)/㈱ ...).  Auto-fixed.
  review  differences that almost always are variants but could be two real answers: ひらがな/カタカナ,
          大小文字, 送り仮名 (取組済/取り組み済み), 長音・中点, 前株/後株.  Proposed only; applied with
          ``kami fix --variants all``.

Only *answer-like* columns are examined: text columns with few distinct values (a column of
unique names or addresses is not a 選択肢回答).  Original implementation.
"""
from __future__ import annotations

import re
import unicodedata
from dataclasses import dataclass, field

from .kyujitai import OLD_TO_NEW

# 法人格 (kami's own small dictionary; the rule text lists none).
_FORMS = (("株式会社", "株"), ("有限会社", "有"), ("合同会社", "合"), ("合資会社", "資"))
_WS = re.compile(r"[\s\u3000]+")
FREE_TEXT_HEADER = re.compile(r"氏名|名前|名称|住所|所在地|備考|摘要|メモ|内容|理由|コメント|詳細|説明|意見|URL|メール|電話|番号")


def _legal(s: str) -> str:
    """Expand abbreviations to the spelled-out form, position kept."""
    for full, ab in _FORMS:
        s = s.replace(f"({ab})", full)
    return s


def safe_key(s: str) -> str:
    s = unicodedata.normalize("NFKC", s)
    s = _WS.sub("", s)
    s = "".join(OLD_TO_NEW.get(ch, ch) for ch in s)
    return _legal(s)


def _kata_to_hira(s: str) -> str:
    return "".join(chr(ord(c) - 0x60) if "ァ" <= c <= "ヶ" else c for c in s)


def _strip_forms(s: str) -> str:
    for full, _ in _FORMS:
        s = s.replace(full, "")
    return s


def _punct(s: str) -> str:
    s = re.sub(r"[・\-_./,、]", "", s)
    return re.sub(r"ー$", "", s)


def _is_subsequence(a: str, b: str) -> bool:
    it = iter(b)
    return all(ch in it for ch in a)


_HIRA = re.compile(r"[\u3041-\u309F]")
_KANJI = re.compile(r"[\u3400-\u9FFF々]")


def _okurigana_related(a: str, b: str) -> bool:
    """One is the other with some hiragana deleted, and ≥2 kanji remain (取組済 / 取り組み済み).
    Requiring a subsequence keeps 落ちる / 落とす apart (different kana, not just omitted ones)."""
    a, b = (a, b) if len(a) <= len(b) else (b, a)
    core_a, core_b = _HIRA.sub("", a), _HIRA.sub("", b)
    if core_a != core_b or len(_KANJI.findall(core_a)) < 2:
        return False
    return a != b and _is_subsequence(a, b)


@dataclass
class VariantGroup:
    column: str
    canonical: str
    members: dict[str, int]  # raw spelling -> number of cells
    tier: str  # "safe" | "review"
    reasons: list[str] = field(default_factory=list)

    @property
    def variants(self) -> list[str]:
        return [m for m in self.members if m != self.canonical]

    def describe(self) -> str:
        ms = "」「".join(self.members)
        why = "、".join(self.reasons)
        if self.tier == "safe":
            return f"「{ms}」は同じ回答の表記ゆれです({why})。「{self.canonical}」に統一します。"
        return f"「{ms}」は表記ゆれの疑いがあります({why})。「{self.canonical}」への統一を提案します(意味が同じか人の確認が必要)。"


def column_is_answer_like(header: str, values: list[str]) -> bool:
    if FREE_TEXT_HEADER.search(header or ""):
        return False
    vals = [v for v in values if v]
    if len(vals) < 3:
        return False
    distinct = len(set(vals))
    return distinct <= 12 or distinct * 2 <= len(vals)


def _reasons(a: str, b: str) -> list[str]:
    """Why two raw spellings are considered the same (for the human-readable report)."""
    out = []
    na, nb = unicodedata.normalize("NFKC", a), unicodedata.normalize("NFKC", b)
    if a != b and na == nb:
        out.append("全角・半角の違い")
    if _WS.sub("", na) == _WS.sub("", nb) and _WS.search(na) != _WS.search(nb):
        out.append("空白の有無")
    if any(ch in OLD_TO_NEW for ch in a + b) and "".join(OLD_TO_NEW.get(c, c) for c in na) == "".join(OLD_TO_NEW.get(c, c) for c in nb) and na != nb:
        out.append("旧字体と新字体")
    if _legal(na) == _legal(nb) and na != nb:
        out.append("法人格の略記")
    return out


def find_variants(header: str, values: list) -> list[VariantGroup]:
    """Variant groups in one column (empty list if the column is not answer-like)."""
    texts = [v.strip() if isinstance(v, str) else "" for v in values]
    if not column_is_answer_like(header, texts):
        return []
    counts: dict[str, int] = {}
    first: dict[str, int] = {}
    for i, t in enumerate(texts):
        if not t or len(t) < 2 and not _KANJI.search(t) and not _HIRA.search(t):
            continue
        counts[t] = counts.get(t, 0) + 1
        first.setdefault(t, i)
    # 1. safe groups
    groups: dict[str, list[str]] = {}
    for t in counts:
        groups.setdefault(safe_key(t), []).append(t)
    # 2. review merges between safe groups
    keys = list(groups)
    parent = {k: k for k in keys}

    def find(k):
        while parent[k] != k:
            parent[k] = parent[parent[k]]
            k = parent[k]
        return k

    review_link: dict[tuple[str, str], list[str]] = {}

    def link(a, b, why: list[str]):
        ra, rb = find(a), find(b)
        if ra != rb:
            parent[rb] = ra
        review_link[(a, b)] = why

    def rkey(k):
        return _punct(_kata_to_hira(_strip_forms(k).lower()))

    by_r: dict[str, list[str]] = {}
    for k in keys:
        rk = rkey(k)
        if len(rk) >= 2:
            by_r.setdefault(rk, []).append(k)
    for rk, ks in by_r.items():
        for a, b in zip(ks, ks[1:]):
            why = []
            if a.lower() == b.lower() and a != b:
                why.append("英字の大文字・小文字")
            if _strip_forms(a) == _strip_forms(b) and a != b:
                why.append("法人格の位置(前株・後株)")
            if _kata_to_hira(a) == _kata_to_hira(b) and a != b:
                why.append("ひらがなとカタカナの違い")
            if not why:
                why.append("長音や中点などの記号の違い")
            link(a, b, why)
    hk = [k for k in keys if len(_KANJI.findall(k)) >= 2]
    for i, a in enumerate(hk):
        for b in hk[i + 1:]:
            if _okurigana_related(a, b):
                link(a, b, ["送り仮名の違い"])
    merged: dict[str, list[str]] = {}
    for k in keys:
        merged.setdefault(find(k), []).append(k)
    out: list[VariantGroup] = []
    for root, ks in merged.items():
        raws = [t for k in ks for t in groups[k]]
        if len(raws) < 2:
            continue
        tier = "review" if len(ks) > 1 else "safe"
        members = {t: counts[t] for t in sorted(raws, key=lambda t: first[t])}
        canonical = _choose(members, tier)
        reasons: list[str] = []
        for t in raws:
            if t != canonical:
                reasons += _reasons(t, canonical)
        for (a, b), why in review_link.items():
            if find(a) == root:
                reasons += why
        reasons = list(dict.fromkeys(reasons)) or ["表記の違い"]
        out.append(VariantGroup(header, canonical, members, tier, reasons))
    return out


def _choose(members: dict[str, int], tier: str) -> str:
    """Most frequent spelling; ties prefer the clean form (no spaces, half-width digits/Latin, 新字体, 法人格を略さない)."""
    order = {t: i for i, t in enumerate(members)}

    def score(t):
        clean = (not _WS.search(t)) + (unicodedata.normalize("NFKC", t) == t) \
            + (not any(ch in OLD_TO_NEW for ch in t)) + any(full in t for full, _ in _FORMS)
        return (members[t], clean, -order[t])

    return max(members, key=score)

"""Conservative auto-fix: write tidy, machine-readable copies and log every change.

The original file is never modified.  Anything that cannot be fixed safely is
left as-is and reported as a warning (要確認).
"""
from __future__ import annotations

import csv
import re
from dataclasses import asdict, dataclass, field
from pathlib import Path

from openpyxl import Workbook
from openpyxl.utils import get_column_letter

from .checks import OMISSION_MARKS, OTHER_RE, _is_total_row, is_key_column, kind_of
from .layout import LogicalTable, NoteItem, analyze_layout, unit_of_part
from .textnorm import (
    PREF_CODE, SPECIAL_ONLY, contains_wareki, fix_spacing, paren_seireki, is_cjk, parse_number_text, platform_chars, prefecture_official,
    replace_platform_chars, spacing_problems, split_time_header, to_iso_if_date, wareki_to_seireki,
    zen_to_han_number_text,
)
from .totals import analyze_totals, num_of
from .variants import find_variants
from .workbook import Book, _blank, a1, a1_range, read_book


@dataclass
class Change:
    rule: str
    sheet: str
    cell: str
    action: str
    before: str = ""
    after: str = ""


@dataclass
class OutCell:
    value: object
    coord: tuple[int, int] | None = None
    note: str = ""
    fmt: str = ""


@dataclass
class OutTable:
    name: str
    headers: list[str]
    rows: list[list[OutCell]]
    source: str = ""


@dataclass
class FixResult:
    xlsx: Path
    csvs: list[Path]
    changes_csv: Path
    tables: list[OutTable]
    notes: list[tuple[str, str, str, str]]
    changes: list[Change] = field(default_factory=list)
    warnings: list[Change] = field(default_factory=list)


def _s(v) -> str:
    return "" if v is None else str(v)


class _Fixer:
    def __init__(self, book: Book, drop_hidden: bool, melt: bool, variants: str = "safe", totals: str = "flag"):
        self.variants = variants
        self.totals = totals
        self.extra_tables: list[OutTable] = []
        self.book = book
        self.drop_hidden = drop_hidden
        self.melt = melt
        self.changes: list[Change] = []
        self.warnings: list[Change] = []

    def log(self, rule, sheet, cell, action, before="", after=""):
        self.changes.append(Change(rule, sheet, cell, action, _s(before), _s(after)))

    def warn(self, rule, sheet, cell, action, before=""):
        self.warnings.append(Change(rule, sheet, cell, action, _s(before), ""))

    # ------------------------------------------------------------------
    def run(self):
        tables, notes = [], []
        for sh in self.book.sheets:
            if sh.is_metadata:
                for (r, c), v in sorted(sh.values.items()):
                    notes.append((sh.name, a1(r, c), "既存の注記", _s(v)))
                continue
            if not sh.occupied():
                continue
            lay = analyze_layout(sh)
            for n in lay.notes:
                cell = a1(*n.coord) if n.coord[0] else ""
                text = fix_spacing(replace_platform_chars(_s(n.text)).replace("\r", "").replace("\n", " / "))
                notes.append((sh.name, cell, n.kind, text))
                rule = "L1-10" if n.kind.startswith("オブジェクト") else "L1-04"
                self.log(rule, sh.name, cell, f"{n.kind}を「注記」シートへ移動", n.text, text)
            for m in sh.merged:
                self.log("L1-12", sh.name, a1_range(*m), "セル結合を解除し、同じ値を各セルに複製", sh.raw(m[0], m[1]), sh.raw(m[0], m[1]))
            if sh.hidden_rows or sh.hidden_cols:
                act = "非表示の行・列を削除(--drop-hidden)" if self.drop_hidden else "非表示の行・列を表示して残した(不要なら --drop-hidden)"
                self.warn("L1-13", sh.name, ",".join([f"{r}行" for r in sorted(sh.hidden_rows)] +
                                                     [get_column_letter(c) + "列" for c in sorted(sh.hidden_cols)]), act)
            if not lay.logical:
                self.warn("L1-04", sh.name, "", "表として読み取れる部分が見つからず、内容をすべて「注記」シートへ移しました。方眼紙の申請書やフォームなど、表になっていないシートは kami の対象外です。元ファイルを確認してください")
            multi = len(lay.logical) > 1
            if multi:
                self.log("L1-02", sh.name, "", f"1シートの{len(lay.logical)}個の表を別々のシートに分割")
            for t in lay.logical:
                name = f"{sh.name}_表{t.index + 1}" if multi else sh.name
                tables.append(self.table(t, name, [str(n.text) for n in t.notes_above]))
        return tables, notes

    # ------------------------------------------------------------------
    def table(self, t: LogicalTable, name: str, unit_notes: list[str]) -> OutTable:
        sh = t.sheet
        reg = t.region
        for r in reg.blank_rows:
            self.log("L1-03", sh.name, f"{r}行目", "表の途中の空白行を削除")
        for c in reg.blank_cols:
            self.log("L1-03", sh.name, f"{get_column_letter(c)}列", "表の途中の空白列を削除")
        for w in reg.wraps:
            self.log("L1-03", sh.name, a1_range(w.r0, w.c0, w.r1, w.c1), "折り返された表の続きを下につなげた")
        if reg.block.r0 != 1 or reg.block.c0 != 1 or reg.header_rows > 1:
            self.log("L3-01", sh.name, a1(reg.block.r0, reg.block.c0), "項目名行を1行目、データを2行目からにした")
        cols = list(t.columns)
        keep_rows = [i for i, r in enumerate(t.row_ids) if not (self.drop_hidden and r in sh.hidden_rows)]
        keep_cols = [j for j, c in enumerate(cols) if not (self.drop_hidden and c.sheet_col in sh.hidden_cols)]
        headers = []
        for j in keep_cols:
            c = cols[j]
            h = c.header
            if c.unit:
                h = f"{h}({c.unit})"
            raw = "/".join(_s(x) for x in c.raw_parts if x is not None)
            if len(t.header_row_ids) > 1 and len([p for p in c.raw_parts if not _blank(p)]) > 1:
                self.log("L2-03", sh.name, get_column_letter(c.sheet_col) + "列", "複数行の項目名を1行にまとめた", raw, h)
            elif raw and raw != h:
                rule = "L1-08" if platform_chars(raw) else ("L3-05" if wareki_to_seireki(fix_spacing(raw)) else "L1-06")
                self.log(rule, sh.name, a1(*c.header_coords[-1]), "項目名を整形", raw, h)
            headers.append(h)
        rows = [[OutCell(t.rows[i][j].value, t.rows[i][j].coord, fmt=sh.number_formats.get(t.rows[i][j].coord, "")) for j in keep_cols]
                for i in keep_rows]
        tb = OutTable(name, headers, rows, sh.name)
        self._formulas(tb, sh)
        self._join_split_char_columns(tb)
        self._clean_text(tb)
        self._fill_omissions(tb)
        self._omission_marks(tb)
        self._units_from_notes(tb, unit_notes)
        self._numbers(tb)
        self._multi_numbers(tb)
        self._other_detail(tb)
        self._wareki(tb)
        self._prefectures(tb)
        self._variants(tb)
        self._format_memo(tb, sh)
        self._note_columns(tb)
        self._totals(tb)
        if self.melt:
            tb = self._melt(tb)
        self._unique_headers(tb)
        return tb

    # ------------------------------------------------------------------ steps
    def _formulas(self, tb, sh):
        for row in tb.rows:
            for oc in row:
                if oc.coord in sh.formulas:
                    cached = sh.cached.get(oc.coord)
                    if cached is not None:
                        self.log("L2-06", sh.name, a1(*oc.coord), "数式を計算結果の値に置換", sh.raw(*oc.coord), cached)
                        oc.value = cached
                    else:
                        self.warn("L2-06", sh.name, a1(*oc.coord), "計算結果が保存されていない数式のため、そのまま残した(要確認)", sh.raw(*oc.coord))

    def _join_split_char_columns(self, tb: OutTable):
        j = 0
        while j < len(tb.headers) - 1:
            if not (len(tb.headers[j]) == 1 and is_cjk(tb.headers[j])):
                j += 1
                continue
            k = j + 1
            first = [r[j].value for r in tb.rows]
            while k < len(tb.headers) and len(tb.headers[k]) == 1 and is_cjk(tb.headers[k]):
                col = [r[k].value for r in tb.rows]
                if col != first and not all(_blank(v) for v in col):
                    break
                k += 1
            if k - j >= 2:
                joined = "".join(tb.headers[j:k])
                self.log("L1-12", tb.source, f"{tb.headers[j]}…{tb.headers[k - 1]}", "1文字ずつ分かれた項目名を1つの列にまとめた",
                         "|".join(tb.headers[j:k]), joined)
                tb.headers[j:k] = [joined]
                for r in tb.rows:
                    r[j:k] = [r[j]]
            j += 1

    def _clean_text(self, tb):
        for row in tb.rows:
            for oc in row:
                v = oc.value
                if not isinstance(v, str):
                    continue
                cell = a1(*oc.coord) if oc.coord else ""
                if platform_chars(v):
                    nv = replace_platform_chars(v)
                    self.log("L1-08", tb.source, cell, "機種依存文字を置換", v, nv)
                    v = nv
                if spacing_problems(v):
                    nv = fix_spacing(v)
                    self.log("L1-06", tb.source, cell, "体裁用の空白・改行を削除", v, nv)
                    v = nv
                oc.value = v if v != "" else None

    def _omission_marks(self, tb):
        for j, k in enumerate(self._kinds(tb)):
            if k not in ("label", "code", "time"):
                continue
            for i in range(1, len(tb.rows)):
                oc = tb.rows[i][j]
                if isinstance(oc.value, str) and oc.value.strip() in OMISSION_MARKS:
                    before = oc.value
                    oc.value = tb.rows[i - 1][j].value
                    self.log("L2-02", tb.source, a1(*oc.coord), "省略記号を上の行の値に置換", before, oc.value)

    def _kinds(self, tb):
        return [kind_of(h, [r[j].value for r in tb.rows]) for j, h in enumerate(tb.headers)]

    def _fill_omissions(self, tb):
        kinds = self._kinds(tb)
        first_num = next((j for j, k in enumerate(kinds) if k == "numeric"), len(kinds))
        for j in range(first_num):
            if not is_key_column(kinds[j], [r[j].value for r in tb.rows]):
                continue
            prev_row = None
            for row in tb.rows:
                oc = row[j]
                v = oc.value
                has_data = any(not _blank(x.value) for x in row[j + 1:])
                child = j + 1 < len(row) and kinds[j + 1] in ("label", "code", "time") and not _blank(row[j + 1].value)
                has_data = has_data and child
                if False:
                    oc.value = prev_row[j].value
                    self.log("L2-02", tb.source, a1(*oc.coord), "省略記号を上の行の値に置換", v, oc.value)
                elif prev_row is not None and _blank(v) and has_data and not _is_total_row(row, j):
                    same_left = all(row[i].value == prev_row[i].value for i in range(j))
                    if same_left:
                        oc.value = prev_row[j].value
                        self.log("L2-02", tb.source, a1(*oc.coord) if oc.coord else "", "省略された項目値を上の行から補完", "", oc.value)
                    else:
                        self.warn("L2-02", tb.source, a1(*oc.coord) if oc.coord else "", "空欄だが左の項目が上の行と異なるため補完しなかった(要確認)")
                if not _blank(oc.value):
                    prev_row = row

    def _units_from_notes(self, tb, unit_notes):
        units = set()
        for s in unit_notes:
            for m in re.finditer(r"単位\s*[:：]\s*([^\s)）、,]+)", zen_to_han_number_text(s)):
                u = unit_of_part(m.group(1))
                if u:
                    units.add(u)
        if len(units) != 1:
            return
        u = units.pop()
        for j, k in enumerate(self._kinds(tb)):
            if k == "numeric" and not re.search(r"\([^)]*\)$", tb.headers[j]) and not re.search(r"率|割合|%", tb.headers[j]):
                new = f"{tb.headers[j]}({u})"
                self.log("L3-04", tb.source, tb.headers[j], "欄外の「単位」注記を項目名に反映", tb.headers[j], new)
                tb.headers[j] = new

    def _numbers(self, tb):
        for j, k in enumerate(self._kinds(tb)):
            if k != "numeric":
                continue
            parsed = {}
            for i, row in enumerate(tb.rows):
                v = row[j].value
                if isinstance(v, str) and not SPECIAL_ONLY.match(v.strip()):
                    p = parse_number_text(v)
                    if p:
                        parsed[i] = p
            units = {p.unit for p in parsed.values() if p.unit}
            if len(units) > 1:
                for i, p in parsed.items():
                    if p.unit:
                        self.warn("L2-01", tb.source, a1(*tb.rows[i][j].coord), "列内で単位が混在しているため数値化しなかった(要確認)", tb.rows[i][j].value)
                parsed = {i: p for i, p in parsed.items() if not p.unit}
            for i, p in parsed.items():
                oc = tb.rows[i][j]
                before = oc.value
                oc.value = p.value
                if p.note:
                    oc.note = (oc.note + " " + p.note).strip()
                self.log("L2-01", tb.source, a1(*oc.coord), "文字列の数値を数値に変換" + ("(注記は別列へ)" if p.note else ""), before, p.value)
            if len(units) == 1:
                u = units.pop()
                if f"({u})" not in tb.headers[j]:
                    new = f"{tb.headers[j]}({u})"
                    self.log("L3-04", tb.source, tb.headers[j], "セル内の単位を項目名へ移した", tb.headers[j], new)
                    tb.headers[j] = new
            for row in tb.rows:
                v = row[j].value
                if isinstance(v, str) and not SPECIAL_ONLY.match(v.strip()):
                    self.warn("L2-01", tb.source, a1(*row[j].coord) if row[j].coord else "", "数値の列にある数値でない値を残した(要確認)", v)

    _PAIR = re.compile(r"^\s*([\d,]+(?:\.\d+)?)\s*[(（]\s*([\d,]+(?:\.\d+)?)\s*[)）]\s*$")

    def _multi_numbers(self, tb):
        j = 0
        while j < len(tb.headers):
            vals = [r[j].value for r in tb.rows if not _blank(r[j].value)]
            ms = [self._PAIR.match(zen_to_han_number_text(v)) if isinstance(v, str) else None for v in vals]
            if vals and sum(1 for m in ms if m) / len(vals) >= 0.8:
                h = tb.headers[j]
                hm = re.match(r"^(.+?)[(（](.+)[)）]$", h)
                h1, h2 = (hm.group(1), hm.group(2)) if hm else (h, f"{h}_括弧内")
                tb.headers[j:j + 1] = [h1, h2]
                for r in tb.rows:
                    oc = r[j]
                    m = self._PAIR.match(zen_to_han_number_text(oc.value)) if isinstance(oc.value, str) else None
                    if m:
                        a, b = (float(x.replace(",", "")) for x in m.groups())
                        a, b = (int(a) if a.is_integer() else a), (int(b) if b.is_integer() else b)
                        self.log("L1-07", tb.source, a1(*oc.coord), "1セルの2つの数値を2列に分割", oc.value, f"{a} | {b}")
                        r[j:j + 1] = [OutCell(a, oc.coord), OutCell(b, oc.coord)]
                    else:
                        r[j:j + 1] = [oc, OutCell(None, oc.coord)]
                j += 2
                continue
            j += 1

    def _other_detail(self, tb):
        j = 0
        while j < len(tb.headers):
            if not any(isinstance(r[j].value, str) and OTHER_RE.match(r[j].value) for r in tb.rows):
                j += 1
                continue
            tb.headers.insert(j + 1, f"{tb.headers[j]}_その他詳細")
            for r in tb.rows:
                oc = r[j]
                m = OTHER_RE.match(oc.value) if isinstance(oc.value, str) else None
                if m:
                    self.log("L2-05", tb.source, a1(*oc.coord), "「その他」の詳細を別列に分離", oc.value, f"その他 | {m.group('d')}")
                    r.insert(j + 1, OutCell(m.group("d"), oc.coord))
                    oc.value = "その他"
                else:
                    r.insert(j + 1, OutCell(None, oc.coord))
            j += 2

    @staticmethod
    def _row_has_seireki(row, j) -> bool:
        for k, oc in enumerate(row):
            v = oc.value
            if k != j and (hasattr(v, "year") or (isinstance(v, str) and re.match(r"^(19|20)\d{2}", v.strip()))):
                return True
        return False

    def _wareki(self, tb):
        j = 0
        while j < len(tb.headers):
            vals = [r[j].value for r in tb.rows if not _blank(r[j].value)]
            if vals and all(paren_seireki(v) for v in vals) and any(contains_wareki(v) for v in vals):
                tb.headers.insert(j + 1, f"{tb.headers[j]}_和暦")
                for r in tb.rows:
                    oc = r[j]
                    orig = oc.value
                    if paren_seireki(orig):
                        new = f"{paren_seireki(orig)}年"
                        self.log("L3-05", tb.source, a1(*oc.coord), "括弧内の西暦を取り出した(元の表記は「_和暦」列に保持)", orig, new)
                        oc.value = new
                        r.insert(j + 1, OutCell(fix_spacing(orig), oc.coord))
                    else:
                        r.insert(j + 1, OutCell(None, oc.coord))
                j += 2
                continue
            needs = [r for r in tb.rows if isinstance(r[j].value, str) and wareki_to_seireki(r[j].value)]
            if needs and all(self._row_has_seireki(r, j) for r in needs):
                j += 1  # 和暦に西暦が併記済み (allowed by the rule)
                continue
            converted = False
            originals = []
            for r in tb.rows:
                oc = r[j]
                v = to_iso_if_date(oc.value)
                if v is not oc.value:
                    oc.value = v
                originals.append(oc.value)
                if isinstance(oc.value, str):
                    w = wareki_to_seireki(oc.value)
                    if w:
                        self.log("L3-05", tb.source, a1(*oc.coord), "和暦を西暦に変換(元の表記は「_和暦」列に保持)", oc.value, w)
                        oc.value = w
                        converted = True
            if converted:
                tb.headers.insert(j + 1, f"{tb.headers[j]}_和暦")
                for r, orig in zip(tb.rows, originals):
                    r.insert(j + 1, OutCell(orig if isinstance(orig, str) and wareki_to_seireki(orig) else None, r[j].coord))
                j += 2
                continue
            j += 1

    def _prefectures(self, tb):
        if any("コード" in h for h in tb.headers):
            return
        for j, h in enumerate(list(tb.headers)):
            vals = [r[j].value for r in tb.rows if isinstance(r[j].value, str) and r[j].value.strip()]
            prefs = [v for v in vals if prefecture_official(v)]
            if not (vals and len(prefs) / len(vals) >= 0.5 and len(prefs) >= 2):
                continue
            if all(prefecture_official(v) == v for v in prefs):
                continue
            code_h = "都道府県コード"
            tb.headers.insert(j + 1, code_h)
            for r in tb.rows:
                oc = r[j]
                off = prefecture_official(oc.value) if isinstance(oc.value, str) else None
                if off and off != oc.value:
                    self.log("L3-06", tb.source, a1(*oc.coord), "都道府県名を正式名称に変換", oc.value, off)
                    oc.value = off
                r.insert(j + 1, OutCell(PREF_CODE.get(off) if off else None, oc.coord))
            self.log("L3-06", tb.source, h, "都道府県コード(JIS X 0401)列を追加")
            return

    def _variants(self, tb):
        """L2-04: unify variant spellings.  safe = auto; review = only with variants="all", else 要確認."""
        if self.variants == "off":
            return
        kinds = self._kinds(tb)
        for j, h in enumerate(tb.headers):
            if kinds[j] != "label":
                continue
            vals = [r[j].value for r in tb.rows]
            if sum(1 for v in vals if isinstance(v, str) and prefecture_official(v)) * 2 >= max(1, sum(1 for v in vals if v)):
                continue
            for g in find_variants(h, vals):
                apply = g.tier == "safe" or self.variants == "all"
                for r in tb.rows:
                    oc = r[j]
                    if isinstance(oc.value, str) and oc.value.strip() in g.members and oc.value.strip() != g.canonical:
                        if apply:
                            self.log("L2-04", tb.source, a1(*oc.coord) if oc.coord else "",
                                     "表記ゆれを統一(" + "、".join(g.reasons) + (")" if g.tier == "safe" else "・提案を適用)"), oc.value, g.canonical)
                            oc.value = g.canonical
                        else:
                            self.warn("L2-04", tb.source, a1(*oc.coord) if oc.coord else "",
                                      f"表記ゆれの疑い({'、'.join(g.reasons)})。「{g.canonical}」に統一する提案(自動では直していません。"
                                      "同じ意味なら kami fix --variants all)", oc.value)

    def _totals(self, tb):
        """K-01/K-02 advisory: flag (default) or move verified total rows/columns to separate sheets."""
        if self.totals == "off":
            return
        grid = [[oc.value for oc in r] for r in tb.rows]
        found = analyze_totals(tb.headers, grid)
        if not found:
            return
        move_rows, move_cols = [], []
        for f in found:
            where = (a1(*tb.rows[f.index][0].coord) if tb.rows[f.index][0].coord else f"{f.index + 1}行目") if f.kind == "row" \
                else tb.headers[f.index]
            kind = "行" if f.kind == "row" else "列"
            if f.status == "mismatch":
                if f.kind == "row":
                    bad = "、".join(f"「{tb.headers[j]}」{a:g}≠内訳の和{e:g}" for j, a, e in f.mismatches[:3])
                else:
                    bad = "、".join(f"{tb.rows[i][f.index].coord[0] if tb.rows[i][f.index].coord else i + 2}行目 {a:g}≠{e:g}" for i, a, e in f.mismatches[:3])
                who = ""
                if f.kind == "row" and f.omitted:
                    who = "・".join(f"「{_s(tb.rows[k][0].value)[:12]}」" for k in f.omitted) + "の行が合計に足されていない可能性。"
                self.warn("K-02", tb.source, where, f"合計{kind}「{f.label}」が内訳の和と一致しません({bad})。{who}合計範囲漏れの可能性があるため動かさず残した")
            elif f.status == "verified" and self.totals == "separate":
                (move_rows if f.kind == "row" else move_cols).append(f)
            else:
                state = "内訳の和と一致" if f.status == "verified" else "内訳の和は未確認"
                self.warn("K-01", tb.source, where, f"合計・小計の{kind}「{f.label}」を明細と同じ表に残した({state}。分けるには kami fix --totals separate)")
        if move_rows:
            idx = [f.index for f in move_rows]
            self.extra_tables.append(OutTable(f"{tb.name}_合計行"[:31], list(tb.headers), [tb.rows[i] for i in idx], tb.source))
            for f in move_rows:
                self.log("K-01", tb.source, a1(*tb.rows[f.index][0].coord) if tb.rows[f.index][0].coord else f"{f.index + 1}行目",
                         f"合計・小計の行「{f.label}」を「{tb.name}_合計行」シートへ分離(内訳の和と一致を確認済み)")
            tb.rows[:] = [r for i, r in enumerate(tb.rows) if i not in idx]
        if move_cols:
            drop = {f.index for f in move_cols}
            ids = [j for j in range(len(tb.headers))
                   if not num_of_col(tb, j) or re.search(r"コード|番号|ID$|code", tb.headers[j], re.I)]
            keep = sorted(set(ids) | drop)
            self.extra_tables.append(OutTable(f"{tb.name}_合計列"[:31], [tb.headers[j] for j in keep], [[r[j] for j in keep] for r in tb.rows], tb.source))
            for f in move_cols:
                self.log("K-01", tb.source, tb.headers[f.index], f"合計の列「{f.label}」を「{tb.name}_合計列」シートへ分離(内訳の和と一致を確認済み)")
            tb.headers[:] = [h for j, h in enumerate(tb.headers) if j not in drop]
            for r in tb.rows:
                r[:] = [oc for j, oc in enumerate(r) if j not in drop]

    def _format_memo(self, tb, sh):
        memos = []
        any_styled = False
        for r in tb.rows:
            parts = []
            for h, oc in zip(tb.headers, r):
                if not oc.coord or _blank(oc.value):
                    continue
                f = []
                if oc.coord in sh.fills:
                    f.append(f"背景色#{sh.fills[oc.coord]}")
                if oc.coord in sh.font_colors:
                    f.append(f"文字色#{sh.font_colors[oc.coord]}")
                if oc.coord in sh.bold:
                    f.append("太字")
                if f:
                    parts.append(f"{h}:{'/'.join(f)}")
            memos.append("; ".join(dict.fromkeys(parts)))
            any_styled |= bool(parts)
        total = sum(1 for r in tb.rows for oc in r if oc.coord and not _blank(oc.value))
        styled = sum(1 for m in memos if m)
        styled_cells = sum(m.count(":") for m in memos if m)
        if any_styled and styled_cells < total:
            tb.headers.append("書式メモ")
            for r, m in zip(tb.rows, memos):
                r.append(OutCell(m or None))
            self.log("L1-11", tb.source, "", f"色・太字で区別されていた{styled}行の情報を「書式メモ」列に文字で残した")
            self.warn("L1-11", tb.source, "", "色や太字の意味(例: 黄色=速報値)は機械には分からないため、書式メモを見て意味のある値に置き換えてください")

    def _note_columns(self, tb):
        j = 0
        while j < len(tb.headers):
            if any(r[j].note for r in tb.rows):
                tb.headers.insert(j + 1, f"{tb.headers[j]}_注記")
                for r in tb.rows:
                    r.insert(j + 1, OutCell(r[j].note or None))
                j += 2
                continue
            j += 1

    def _melt(self, tb: OutTable) -> OutTable:
        times = {}
        for j, h in enumerate(tb.headers):
            base = re.sub(r"\(([^)]*)\)$", "", h)
            st = split_time_header(base)
            if st:
                times[j] = st
        if len(times) < 2:
            return tb
        note_of = {}
        for j in times:
            if j + 1 < len(tb.headers) and tb.headers[j + 1] == f"{tb.headers[j]}_注記":
                note_of[j] = j + 1
        id_js = [j for j in range(len(tb.headers)) if j not in times and j not in note_of.values()]
        rests = list(dict.fromkeys(rest for _, rest in times.values()))
        units = {}
        for j, (t, rest) in times.items():
            m = re.search(r"\(([^)]*)\)$", tb.headers[j])
            if m:
                units.setdefault(rest, set()).add(m.group(1))
        period_order = list(dict.fromkeys(t for t, _ in times.values()))
        val_headers = []
        for rest in rests:
            name = rest or "値"
            u = units.get(rest, set())
            val_headers.append(f"{name}({u.pop()})" if len(u) == 1 else name)
        has_notes = bool(note_of)
        headers = [tb.headers[j] for j in id_js] + ["時点"] + val_headers + (["注記"] if has_notes else [])
        rows = []
        for r in tb.rows:
            for period in period_order:
                vals, notes = [], []
                for rest in rests:
                    j = next((j for j, tr in times.items() if tr == (period, rest)), None)
                    vals.append(r[j] if j is not None else OutCell(None))
                    if j in note_of and r[note_of[j]].value:
                        notes.append(_s(r[note_of[j]].value))
                rows.append([r[j] for j in id_js] + [OutCell(period)] + vals + ([OutCell(" ".join(notes) or None)] if has_notes else []))
        self.log("L3-09", tb.source, ", ".join(tb.headers[j] for j in list(times)[:3]) + " …",
                 f"横持ち({len(times)}列)を縦持ちに変換", f"{len(tb.rows)}行×{len(tb.headers)}列", f"{len(rows)}行×{len(headers)}列")
        return OutTable(tb.name, headers, rows, tb.source)

    def _unique_headers(self, tb):
        seen = {}
        for j, h in enumerate(tb.headers):
            if not h:
                h = f"項目名なし_{get_column_letter(j + 1)}"
                tb.headers[j] = h
                self.warn("L1-05", tb.source, get_column_letter(j + 1) + "列", "項目名がないため仮の名前を付けた(要確認)")
            if h in seen:
                seen[h] += 1
                new = f"{h}_{seen[h]}"
                self.log("L2-03", tb.source, h, "重複する項目名に番号を付けた", h, new)
                tb.headers[j] = new
            else:
                seen[h] = 1


def num_of_col(tb: OutTable, j: int) -> bool:
    """True if column j is mostly numeric (so it is not an id column)."""
    vals = [r[j].value for r in tb.rows if r[j].value is not None]
    return bool(vals) and sum(1 for v in vals if num_of(v) is not None) / len(vals) >= 0.5


_BAD = re.compile(r"[\[\]:*?/\\]")


def build_tables(path, drop_hidden: bool = False, melt: bool = True, variants: str = "safe", totals: str = "flag"):
    """Run the fix pipeline in memory.  Returns (fixer, tables, note_rows)."""
    book = read_book(path)
    if book.fmt == "other":
        raise ValueError(f"読み込めない形式です: {book.read_error}")
    fx = _Fixer(book, drop_hidden, melt, variants, totals)
    tables, note_rows = fx.run()
    tables += fx.extra_tables
    if book.fmt == "xls":
        fx.log("L1-01", "", "", "旧形式 .xls を .xlsx で保存し直した", Path(path).name, Path(path).stem + "_tidy.xlsx")
    return fx, tables, note_rows


def write_result(tables, note_rows, changes, warnings, out_dir, stem, write_csv: bool = True, notes: str = "sheet") -> FixResult:
    out = Path(out_dir)
    out.mkdir(parents=True, exist_ok=True)
    wb = Workbook()
    wb.remove(wb.active)
    used = set()
    csvs = []
    for tb in tables:
        nm = _BAD.sub("_", tb.name)[:31] or "data"
        while nm in used:
            nm = (nm[:28] + f"_{len(used)}")[:31]
        used.add(nm)
        ws = wb.create_sheet(nm)
        ws.append(tb.headers)
        for r in tb.rows:
            ws.append([_cell_out(oc.value) for oc in r])
        for i, r in enumerate(tb.rows, start=2):
            for j, oc in enumerate(r, start=1):
                cell = ws.cell(i, j)
                if isinstance(cell.value, str) and cell.value.startswith("="):
                    cell.data_type = "s"
                if oc.fmt and isinstance(cell.value, (int, float)):
                    cell.number_format = oc.fmt
        _style(ws)
        _autosize(ws)
        if write_csv:
            p = out / f"{stem}_{nm}.csv"
            with open(p, "w", newline="", encoding="utf-8-sig") as f:
                w = csv.writer(f, quoting=csv.QUOTE_MINIMAL)
                w.writerow(tb.headers)
                for r in tb.rows:
                    w.writerow(["" if oc.value is None else _cell_out(oc.value) for oc in r])
            csvs.append(p)
    if note_rows and notes == "sheet":
        ws = wb.create_sheet("注記")
        ws.append(["元シート", "元セル", "種類", "内容"])
        for n in note_rows:
            ws.append(list(n))
        _style(ws)
        _autosize(ws)
    elif note_rows:
        with open(out / f"{stem}_notes.csv", "w", newline="", encoding="utf-8-sig") as f:
            w = csv.writer(f)
            w.writerow(["元シート", "元セル", "種類", "内容"])
            w.writerows(note_rows)
    if not wb.sheetnames:
        wb.create_sheet("data")
    xlsx = out / f"{stem}_tidy.xlsx"
    wb.save(xlsx)
    ch = out / f"{stem}_changes.csv"
    with open(ch, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f)
        w.writerow(["種別", "ルール", "シート", "セル", "内容", "変更前", "変更後"])
        for c in changes:
            w.writerow(["修正", c.rule, c.sheet, c.cell, c.action, c.before.replace("\n", "⏎"), c.after])
        for c in warnings:
            w.writerow(["要確認", c.rule, c.sheet, c.cell, c.action, c.before.replace("\n", "⏎"), ""])
    return FixResult(xlsx, csvs, ch, tables, note_rows, changes, warnings)


def fix(path, out_dir, drop_hidden: bool = False, melt: bool = True, write_csv: bool = True,
        notes: str = "sheet", variants: str = "safe", totals: str = "flag") -> FixResult:
    """notes="sheet": notes go to a 「注記」 sheet (総務省1-3「注釈を別シートに記載する」);
    notes="csv": notes go to <stem>_notes.csv so the xlsx holds data sheets only.
    variants: "safe" (default; auto-unify only safe spelling variants), "all" (also apply proposals), "off".
    totals: "flag" (default; leave total rows/columns, report them), "separate" (move verified ones to their own
    sheets), "off"."""
    fx, tables, note_rows = build_tables(path, drop_hidden, melt, variants, totals)
    return write_result(tables, note_rows, fx.changes, fx.warnings, out_dir, Path(path).stem, write_csv, notes)


def _style(ws):
    """Basic, meaning-free formatting: bold header, light fill, frozen header row, filter."""
    from openpyxl.styles import Font, PatternFill
    if ws.max_row < 1 or ws.max_column < 1:
        return
    for cell in ws[1]:
        cell.font = Font(bold=True)
        cell.fill = PatternFill("solid", fgColor="E7EEF7")
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions


def _autosize(ws):
    """Readable column widths (widths carry no meaning, unlike colours)."""
    import unicodedata
    for col in ws.iter_cols():
        w = max((sum(2 if unicodedata.east_asian_width(ch) in "WF" else 1 for ch in str(c.value))
                 for c in col if c.value is not None), default=4)
        ws.column_dimensions[col[0].column_letter].width = min(max(6, w + 2), 40)
    ws.page_setup.orientation = "landscape"
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0


def _cell_out(v):
    v = to_iso_if_date(v)
    if isinstance(v, float) and v.is_integer() and abs(v) < 1e15:
        return int(v)
    return v

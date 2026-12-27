"""Diagnose a workbook against the rules in rules.py (original implementation)."""
from __future__ import annotations

import re
from dataclasses import asdict, dataclass, field
from pathlib import Path

from .layout import LogicalTable, SheetLayout, ambiguous_first_row, analyze_layout, header_units, note_unit
from .rules import RULES
from .totals import analyze_totals, is_total_label
from .variants import column_is_answer_like, find_variants
from .textnorm import (
    SPECIAL_ONLY, contains_wareki, is_date_like, paren_seireki, is_cjk, is_number_like, is_two_digit_year_date, is_year_like,
    numeric_tokens, parse_number_text, zen_to_han_number_text, platform_chars, prefecture_official, spacing_problems, fix_spacing, replace_platform_chars,
    identifier_header, number_text_unit, wide_columns,
)
from .workbook import Book, Sheet, _blank, a1, a1_range, read_book

CATEGORICAL_SINGLES = set("男女有無可否済未○×△◎●▲-―・有無計")
OMISSION_MARKS = {"〃", "同", "同上", "″", "々", "\"", "”"}
OTHER_RE = re.compile(r"^\s*その他\s*[（(:：「]\s*(?P<d>.+?)\s*[)）」]?\s*$")


@dataclass
class Issue:
    rule: str
    sheet: str
    cell: str
    message: str
    autofix: bool = False

    def to_dict(self):
        d = asdict(self)
        r = RULES[self.rule]
        d.update(level=r.level, severity=r.severity, rule_name=r.name, soumu=r.soumu_item)
        return d


@dataclass
class Review:
    """An uncertain interpretation is not a failed rule or a score deduction."""
    rule: str
    sheet: str
    cell: str
    action: str


@dataclass
class Diagnosis:
    path: str
    fmt: str
    issues: list[Issue] = field(default_factory=list)
    evaluated: set[str] = field(default_factory=set)
    layouts: list[SheetLayout] = field(default_factory=list)
    warnings: list[Review] = field(default_factory=list)

    def failed(self) -> set[str]:
        return {i.rule for i in self.issues}

    def by_rule(self) -> dict[str, list[Issue]]:
        out: dict[str, list[Issue]] = {}
        for i in self.issues:
            out.setdefault(i.rule, []).append(i)
        return out


# ----------------------------------------------------------------- helpers
def column_kind(t: LogicalTable, j: int) -> str:
    return kind_of(t.columns[j].label, [row[j].value for row in t.rows])


def kind_of(h: str, values: list) -> str:
    """'time' | 'code' | 'numeric' | 'label' | 'empty'."""
    h = h or ""
    if identifier_header(h):
        return "code"
    vals = [v for v in values if not _blank(v)]
    if not vals:
        return "empty"
    if re.search(r"注記|備考|メモ|詳細|_和暦$|_括弧内$", h):
        return "note"
    if all(is_date_like(v) or paren_seireki(v) or (isinstance(v, str) and (contains_wareki(v) or is_two_digit_year_date(v)))
           for v in vals):
        return "time"
    if all(is_year_like(v) for v in vals) and re.search(r"年|時点|期", h or "年"):
        return "time"
    special = [v for v in vals if isinstance(v, str) and SPECIAL_ONLY.match(v.strip())]
    rest = [v for v in vals if not (isinstance(v, str) and SPECIAL_ONLY.match(v.strip()))]
    if not rest:
        return "numeric" if special else "label"
    num = sum(1 for v in rest if is_number_like(v) or _multi_number(v))
    if num / len(rest) >= 0.6:
        return "numeric"
    # Padded or overlong integer tokens can make an unnamed ID column
    # look like categorical text. Do not treat its blanks as ditto marks.
    if not header_units(h):
        protected = False
        for v in rest:
            token = zen_to_han_number_text(str(v)).strip()
            if token in OMISSION_MARKS:
                continue
            if not re.fullmatch(r"[0-9]+", token):
                return "label"
            if len(token) > 15 or (len(token) > 1 and token.startswith("0")):
                protected = True
        if protected:
            return "code"
    return "label"


HEADER_REVIEW = "複数段の項目名か明細かを判別できないため、明細として残します。元の表を確認してください"
ID_REVIEW = "番号・コードの空欄は上の行の値で補完しません。元の表で欠損かどうかを確認してください"
MARK_REVIEW = "上の行の値が不明なため省略記号を残します"


def record_reviews(t: LogicalTable, kinds: list[str]):
    if ambiguous_first_row(t):
        yield "L2-03", t.rows[0][0].coord, HEADER_REVIEW
    for j, kind in enumerate(kinds):
        if kind != "code":
            continue
        for row in t.rows:
            if _blank(row[j].value) and not any(is_total_label(c.value) for c in row):
                yield "L2-02", row[j].coord, ID_REVIEW


def _unit_conflict(header, cells) -> str:
    """Read units even when a long or zero-padded token cannot be converted."""
    declared = header_units(header)
    observed = set()
    percentage_format = unscaled = fraction = False
    for value, fmt in cells:
        if isinstance(value, str):
            text = fix_spacing(replace_platform_chars(value))
            unit = number_text_unit(text)
            if unit:
                observed.add(unit)
            if unit is not None:
                unscaled = True
                if not unit and ("." in text or "．" in text):
                    parsed = parse_number_text(text)
                    fraction |= bool(parsed and 0 < abs(parsed.value) < 1)
        elif isinstance(value, (int, float)) and not isinstance(value, bool):
            # Excel scales the display of a fraction by 100 for an unquoted %.
            if fmt and "%" in re.sub(r'"[^"]*"|\\.', "", fmt):
                percentage_format = True
                observed.add("%")
            else:
                unscaled = True
                fraction |= 0 < abs(value) < 1
    if declared and len(declared | observed) > 1:
        units = "、".join(sorted(declared | observed))
        return f"項目名・注記と明細の単位が一致しません（{units}）。この列は数値化せず、元の単位のまま残します"
    if (percentage_format and unscaled) or ("%" in observed and fraction):
        return "百分率と割合が混在している可能性があります。100倍の換算が必要か判断できないため、この列は数値化しません"
    return ""


def with_note_unit(header: str, kind: str, fallback: str) -> str:
    if fallback and kind == "numeric" and not header_units(header) and not re.search(r"\([^)]*\)$|率|割合|%", header):
        return f"{header}({fallback})"
    return header


def unit_plan(t: LogicalTable, kinds: list[str]) -> tuple[list[str], dict[int, str]]:
    """Use the same effective units and conversion decisions for diagnose and fix."""
    fallback = note_unit(t)
    headers, conflicts = [], {}
    for j, col in enumerate(t.columns):
        h = with_note_unit(col.label, kinds[j], fallback)
        if kinds[j] != "code" and (kinds[j] == "numeric" or header_units(h)):
            cells = ((row[j].value, t.sheet.number_formats.get(row[j].coord, "")) for row in t.rows)
            if reason := _unit_conflict(h, cells):
                conflicts[j] = reason
                h = col.label  # do not impose a conflicting unit from a note
        headers.append(h)
    return headers, conflicts


def _multi_number(v) -> bool:
    return isinstance(v, str) and len(numeric_tokens(v)) >= 2 and parse_number_text(v) is None \
        and not contains_wareki(v) and not re.search(r"[年月日/:]", v) and not is_date_like(v)


def _cells_of_table(t: LogicalTable):
    for j, col in enumerate(t.columns):
        for (r, c), raw in zip(col.header_coords, col.raw_parts):
            yield "header", j, (r, c), raw
    for row in t.rows:
        for j, sc in enumerate(row):
            yield "data", j, sc.coord, sc.value


def _ref(sheet: Sheet, coord) -> str:
    m = sheet.merge_of(*coord)
    return a1_range(*m) if m else a1(*coord)


# ----------------------------------------------------------------- main
def diagnose(path_or_book) -> Diagnosis:
    book = path_or_book if isinstance(path_or_book, Book) else read_book(path_or_book)
    d = Diagnosis(book.path, book.fmt)
    d.evaluated.add("L1-01")
    if book.fmt == "other":
        d.issues.append(Issue("L1-01", "", "", f"このファイル形式は機械で直接読み取れません({book.read_error})。"
                              "Excel(.xlsx)かCSVで保存し直してください。"))
        return d
    if book.fmt == "xls":
        _add(d, "L1-01", "", "", "旧形式の .xls です。ルールは「Excel(.xlsx)」と書いているため、.xlsx で保存し直します(kami fix が行います)。", True)
    data_sheets = [s for s in book.sheets if not s.is_metadata and s.occupied()]
    all_note_text = []
    for sh in book.sheets:
        lay = analyze_layout(sh)
        if sh.is_metadata:
            all_note_text += [str(v) for v in sh.values.values() if isinstance(v, str)]
            continue
        d.layouts.append(lay)
        all_note_text += [n.text for n in lay.notes]
    base = ["L1-02", "L1-03", "L1-04", "L1-05", "L1-06", "L1-07", "L1-08", "L2-02", "L2-03", "L3-01"]
    if book.fmt in ("xlsx", "xls"):
        base += ["L1-10", "L1-11", "L1-12", "L1-13"]
        if book.fmt == "xlsx":  # xlrd gives cached values only: formulas cannot be seen in .xls
            base += ["L2-06"]
    else:
        base += ["L1-14", "L1-15"]
    if data_sheets:
        d.evaluated.update(base)
    for lay in d.layouts:
        if lay.sheet in data_sheets:
            _check_sheet(d, book, lay, all_note_text)
    return d


def _add(d: Diagnosis, rule, sheet, cell, msg, autofix=False):
    it = Issue(rule, sheet, cell, msg, autofix)
    if it not in d.issues:
        d.issues.append(it)


def _check_sheet(d: Diagnosis, book: Book, lay: SheetLayout, note_text: list[str]):
    sh, name = lay.sheet, lay.sheet.name
    # L1-02 ------------------------------------------------------------
    if len(lay.tables) > 1:
        for t in lay.tables[1:]:
            b = t.block
            _add(d, "L1-02", name, a1_range(b.r0, b.c0, b.r1, b.c1),
                 f"1つのシートに表が{len(lay.tables)}個あります。この表は別の表として切り出します。", True)
    # L1-03 ------------------------------------------------------------
    for t in lay.tables:
        for r in t.blank_rows:
            _add(d, "L1-03", name, f"{r}行目", "表の途中に空白行があり、データが分断されています。", True)
        for c in t.blank_cols:
            _add(d, "L1-03", name, f"{a1(t.block.r0, c)[:-len(str(t.block.r0))]}列", "表の途中に空白列があり、データが分断されています。", True)
        for w in t.wraps:
            _add(d, "L1-03", name, a1_range(w.r0, w.c0, w.r1, w.c1),
                 "紙面に収めるために表が折り返されています(同じ見出しが繰り返されている)。1つの表につなげます。", True)
    # L1-04 / L1-10 -------------------------------------------------------
    for n in lay.notes:
        if n.kind.startswith("オブジェクト"):
            continue
        _add(d, "L1-04", name, _ref(sh, n.coord) if n.coord[0] else "",
             f"表の外に{n.kind}「{_short(n.text)}」があります。機械が表の範囲を誤認する原因になるため「注記」シートへ移します。", True)
    if book.fmt in ("xlsx", "xls"):
        for ob in sh.objects:
            where = a1(ob.row, ob.col) if ob.row else ""
            txt = f"(文字:「{_short(ob.text)}」→「注記」シートへ移します)" if ob.text else ""
            _add(d, "L1-10", name, where, f"{ob.kind}が置かれています。プログラムは図形の中身を読めません{txt}。", True)
    # cell-level checks over every table -----------------------------------
    styled_tables = []
    for t in lay.logical:
        _check_table(d, book, sh, t, note_text)
        styled_tables.append(t)
    # L1-06 / L1-08 in notes too
    for n in lay.notes:
        pc = platform_chars(n.text)
        if pc:
            _add(d, "L1-08", name, _ref(sh, n.coord) if n.coord[0] else "", f"機種依存文字 {''.join(pc)} が使われています。", True)
    # L1-12 merged --------------------------------------------------------
    if book.fmt in ("xlsx", "xls"):
        for m in sh.merged:
            v = sh.raw(m[0], m[1])
            _add(d, "L1-12", name, a1_range(*m), f"セルが結合されています(値「{_short(v)}」)。結合を解除し、同じ値を各セルに入れます。", True)
        _check_split_chars(d, sh, lay)
        # L1-13 hidden ------------------------------------------------------
        occ = sh.occupied()
        for r in sorted(sh.hidden_rows):
            if any(rr == r for rr, _ in occ):
                _add(d, "L1-13", name, f"{r}行目", "値の入った行が非表示になっています。表示して残します(不要なら --drop-hidden で削除)。", True)
        for c in sorted(sh.hidden_cols):
            if any(cc == c for _, cc in occ):
                _add(d, "L1-13", name, f"{a1(1, c)[:-1]}列", "値の入った列が非表示になっています。表示して残します(不要なら --drop-hidden で削除)。", True)
    else:
        for r in sh.csv_multiline:
            _add(d, "L1-14", name, f"{r}行目", "1つのデータの中に改行が入っています。")
        for r in sh.csv_bad_width:
            _add(d, "L1-15", name, f"{r}行目", "列の数が見出し行と合いません。カンマを含む値がダブルクォートで囲まれていない可能性があります。")
    # L3-01 ---------------------------------------------------------------
    if lay.tables:
        t0 = lay.tables[0]
        first_row = min(r for r, _ in sh.occupied())
        first_col = min(c for _, c in sh.occupied())
        probs = []
        if first_row != t0.block.r0 or len(lay.tables) > 1:
            probs.append(f"表の前にタイトルや空白行があります(項目名行が{t0.block.r0}行目)")
        elif t0.block.r0 != 1:
            probs.append(f"項目名行が1行目ではありません({t0.block.r0}行目)")
        if t0.header_rows > 1:
            probs.append(f"項目名が{t0.header_rows}行に分かれています")
        if first_col != 1 or t0.block.c0 != 1:
            probs.append("表がA列から始まっていません")
        if probs:
            _add(d, "L3-01", name, a1(t0.block.r0, t0.block.c0), "、".join(probs) + "。1行目が項目名、2行目からデータになるように切り出します。", True)


def _short(v, n=24) -> str:
    s = "" if v is None else str(v).replace("\n", "⏎")
    return s if len(s) <= n else s[: n - 1] + "…"


def _check_split_chars(d: Diagnosis, sh: Sheet, lay: SheetLayout):
    rows: dict[int, list[int]] = {}
    for (r, c), v in sh.values.items():
        if isinstance(v, str) and len(v.strip()) == 1 and is_cjk(v.strip()) and not sh.merge_of(r, c):
            rows.setdefault(r, []).append(c)
    for r, cols in rows.items():
        cols.sort()
        run = [cols[0]]
        for c in cols[1:] + [None]:
            if c is not None and c == run[-1] + 1:
                run.append(c)
                continue
            chars = [sh.raw(r, x).strip() for x in run]
            if len(run) >= 2 and not all(ch in CATEGORICAL_SINGLES for ch in chars):
                _add(d, "L1-12", sh.name, a1_range(r, run[0], r, run[-1]),
                     f"1つの語「{''.join(chars)}」が1文字ずつ別のセルに分かれています(不必要な分離)。", True)
            run = [c] if c is not None else []


def _check_table(d: Diagnosis, book: Book, sh: Sheet, t: LogicalTable, note_text: list[str]):
    name = sh.name
    kinds = [column_kind(t, j) for j in range(len(t.columns))]
    headers, conflicts = unit_plan(t, kinds)
    for rule, coord, reason in record_reviews(t, kinds):
        d.warnings.append(Review(rule, name, a1(*coord), reason))
    for j, reason in conflicts.items():
        location = a1(t.header_row_ids[0], t.columns[j].sheet_col)
        if any(isinstance(r[j].value, str) and number_text_unit(r[j].value) is not None for r in t.rows):
            d.evaluated.add("L2-01")
            _add(d, "L2-01", name, location, reason)
        else:
            d.warnings.append(Review("L2-01", name, location, reason))
    numeric_js = [j for j, k in enumerate(kinds) if k == "numeric"]
    first_num = min([*numeric_js, *conflicts], default=len(t.columns))
    for j in conflicts:
        kinds[j] = "conflict"
    if numeric_js:
        d.evaluated.update({"L2-01", "L1-09", "L3-04"})
    # L1-05 headers ---------------------------------------------------------
    for j, col in enumerate(t.columns):
        if not col.header or col.header.startswith("項目名なし") or \
                (re.fullmatch(r"[\d\s.,\-_]+", col.header) and not is_year_like(col.header)):
            _add(d, "L1-05", name, a1(t.header_row_ids[0], col.sheet_col),
                 f"{a1(1, col.sheet_col)[:-1]}列に意味の分かる項目名がありません(「{col.header}」)。")
    # L2-03 -----------------------------------------------------------------
    seen: dict[str, int] = {}
    for col in t.columns:
        if col.header:
            seen[col.header] = seen.get(col.header, 0) + 1
    for h, n in seen.items():
        if n > 1:
            _add(d, "L2-03", name, "", f"項目名「{h}」が{n}列で重複しています。", True)
    if len(t.header_row_ids) > 1:
        _add(d, "L2-03", name, a1_range(t.header_row_ids[0], t.columns[0].sheet_col, t.header_row_ids[-1], t.columns[-1].sheet_col),
             f"項目名が{len(t.header_row_ids)}行に分かれています。「上段_下段」の1行の項目名にまとめます。", True)
    # cell walk ---------------------------------------------------------------
    time_present = False
    styled = []
    for part, j, coord, v in _cells_of_table(t):
        ref = _ref(sh, coord)
        preserve = part == "data" and (j in conflicts or kinds[j] == "code")
        if isinstance(v, str) and not preserve:
            sp = spacing_problems(v)
            if sp:
                _add(d, "L1-06", name, ref, f"「{_short(v)}」に体裁用の{'・'.join(sp)}があります。", True)
            pc = platform_chars(v)
            if pc:
                _add(d, "L1-08", name, ref, f"機種依存文字 {''.join(pc)} が使われています(「{_short(v)}」)。", True)
            if contains_wareki(v) or is_two_digit_year_date(v):
                time_present = True
                if not _row_has_seireki(t, coord, part) and not re.search(r"(19|20)\d{2}", zen_to_han_number_text(v)):
                    msg = "2桁の年で書かれた日付です。西暦4桁にしてください。" if is_two_digit_year_date(v) else \
                        f"「{_short(v)}」が和暦だけで書かれています。西暦に変換し、元の和暦は別列に残します。"
                    _add(d, "L3-05", name, ref, msg, not is_two_digit_year_date(v))
        if hasattr(v, "year") or (isinstance(v, str) and is_year_like(v)) or (part == "header" and is_year_like(v)):
            time_present = True
        if part == "header":
            continue
        if coord in sh.formulas and book.fmt in ("xlsx", "xls"):
            cached = sh.cached.get(coord)
            _add(d, "L2-06", name, ref, f"数式「{_short(sh.raw(*coord), 30)}」が残っています。"
                 + ("計算結果の値に置き換えます。" if cached is not None else "保存された計算結果がないため自動では置き換えられません。"),
                 cached is not None)
        if coord in sh.fills or coord in sh.font_colors or coord in sh.bold:
            styled.append(coord)
        if preserve:
            continue
        kind = kinds[j]
        if kind == "numeric" and isinstance(v, str) and not SPECIAL_ONLY.match(v.strip()):
            if _multi_number(v):
                _add(d, "L1-07", name, ref, f"1つのセルに複数の数値「{_short(v)}」が入っています。")
            else:
                p = parse_number_text(v)
                if p is not None:
                    extra = []
                    if p.unit:
                        extra.append(f"単位「{p.unit}」")
                    if p.note:
                        extra.append(f"注記「{p.note}」")
                    _add(d, "L2-01", name, ref, f"数値「{_short(v)}」が文字列になっています"
                         + (f"({'・'.join(extra)}を含む)" if extra else "") + "。数値に変換します。", True)
                else:
                    _add(d, "L2-01", name, ref, f"数値の列に数値でない値「{_short(v)}」が混ざっています。")
        if kind == "label" and isinstance(v, str) and v.strip().startswith("その他"):
            d.evaluated.add("L2-05")
        if kind == "label" and isinstance(v, str) and OTHER_RE.match(v):
            d.evaluated.add("L2-05")
            _add(d, "L2-05", name, ref, f"「{_short(v)}」のように「その他」と詳細が同じセルにあります。詳細を別の列に分けます。", True)
    if time_present:
        d.evaluated.add("L3-05")
    _check_variants(d, sh, t, kinds)
    if not conflicts:
        _check_totals(d, sh, t)
    # L1-11 format semantics ------------------------------------------------
    data_cells = [sc.coord for row in t.rows for sc in row if not _blank(sc.value)]
    if styled and book.fmt in ("xlsx", "xls") and len(set(styled)) < len(data_cells):
        cells = sorted(set(styled))
        _add(d, "L1-11", name, ", ".join(a1(*c) for c in cells[:6]) + (" …" if len(cells) > 6 else ""),
             f"{len(cells)}個のセルだけ色や太字で区別されています。意味を文字で「書式メモ」列に残します。", True)
    # L2-02 omissions (label columns left of the first numeric column) ----------
    for j in range(min(first_num, len(t.columns))):
        if not is_key_column(kinds[j], [row[j].value for row in t.rows]):
            continue
        prev = None
        for row in t.rows:
            v = row[j].value
            child = j + 1 < len(row) and kinds[j + 1] in ("label", "code", "time") and not _blank(row[j + 1].value)
            if _blank(v) and prev is not None and child and not _is_total_row(row, j):
                same_left = all(row[i].value == prev[i].value for i in range(j))
                _add(d, "L2-02", name, _ref(sh, row[j].coord),
                     f"項目「{t.columns[j].header}」が空欄で、上の行の値が省略されています。" if same_left else
                     "左の項目が上の行と異なるため、空欄を補完しません。", same_left)
            if not _blank(v):
                prev = row
    for j, k in enumerate(kinds):
        if k not in ("label", "code", "time"):
            continue
        known = False
        for row in t.rows:
            v = row[j].value
            if isinstance(v, str) and v.strip() in OMISSION_MARKS:
                msg = f"「{v.strip()}」で上の行と同じ値を省略しています。上の行の値に置き換えます。"
                _add(d, "L2-02", name, _ref(sh, row[j].coord), msg if known else MARK_REVIEW, known)
            elif not _blank(v) or k == "code":
                known = not _blank(v)
    # L1-09 blank vs zero, L3-03 special symbols, L3-04 units ------------------
    above = [n.text for n in getattr(t, "notes_above", [])]
    has_unit_note = any("単位" in str(s) for s in above)
    for j in numeric_js:
        col = t.columns[j]
        vals = [row[j].value for row in t.rows]
        zeros = sum(1 for v in vals if isinstance(v, (int, float)) and not isinstance(v, bool) and v == 0)
        blanks = sum(1 for row in t.rows if _blank(row[j].value) and any(not _blank(x.value) for x in row))
        if zeros and blanks:
            _add(d, "L1-09", name, col.header, f"列「{col.header}」に0と空欄が混在しています。空欄が「値なし」か「0」かを確認してください。")
        syms = sorted({v.strip() for v in vals if isinstance(v, str) and SPECIAL_ONLY.match(v.strip())})
        if syms:
            d.evaluated.add("L3-03")
            undefined = [s for s in syms if not _symbol_defined(s, note_text)]
            if undefined:
                _add(d, "L3-03", name, col.header, f"列「{col.header}」に特殊記号 {' '.join(undefined)} がありますが、意味の説明が見当たりません。")
        if not (col.unit or has_unit_note or _header_has_unit(col.header) or _units_from_values(vals)):
            _add(d, "L3-04", name, col.header, f"数値の列「{col.header}」に単位が書かれていません。")
    # L3-06 prefectures ----------------------------------------------------
    for j in range(len(t.columns)):
        if kinds[j] in ("code", "conflict"):
            continue
        vals = [row[j].value for row in t.rows if isinstance(row[j].value, str) and row[j].value.strip()]
        prefs = [v for v in vals if prefecture_official(v)]
        if vals and len(prefs) / len(vals) >= 0.5 and len(prefs) >= 2:
            d.evaluated.add("L3-06")
            has_code = any("コード" in c.header for c in t.columns)
            abbrev = [v for v in prefs if prefecture_official(v) != v.strip()]
            if abbrev and not has_code:
                _add(d, "L3-06", name, t.columns[j].header or "",
                     f"都道府県名が略称や不正確な表記です(例:「{abbrev[0].strip()}」)。正式名称に直し、都道府県コード列を追加します。", True)
    # L3-09 wide format ------------------------------------------------------
    plan = wide_columns(headers)
    if len(plan.columns) >= 2:
        d.evaluated.update({"L3-09", "L3-05"})
        location = "、".join(headers[j] for j in plan.columns[:4]) + (" …" if len(plan.columns) > 4 else "")
        conflict = plan.conflict or next(iter(conflicts.values()), "")
        message = (f"{conflict}。縦持ち変換を保留します。項目名と単位を確認してください。"
                   if conflict else f"年・年度が{len(plan.columns)}列に横に並んでいます(横持ち)。「時点」列を持つ縦持ちに変換します。")
        _add(d, "L3-09", name, location, message, not conflict)
    elif t.columns:
        d.evaluated.add("L3-09")


def _check_variants(d: Diagnosis, sh: Sheet, t: LogicalTable, kinds: list[str]):
    """L2-04: variant spellings of the same answer inside one answer-like column."""
    for j, col in enumerate(t.columns):
        if kinds[j] != "label":
            continue
        vals = [row[j].value for row in t.rows]
        strs = [fix_spacing(replace_platform_chars(v)) if isinstance(v, str) else "" for v in vals]
        if sum(1 for v in strs if prefecture_official(v)) * 2 >= max(1, sum(1 for v in strs if v)):
            continue
        if column_is_answer_like(col.header, [v for v in strs if v]):
            d.evaluated.add("L2-04")
        for g in find_variants(col.header, strs):
            first = next(row[j].coord for row, v in zip(t.rows, strs) if v in g.members)
            _add(d, "L2-04", sh.name, _ref(sh, first), f"列「{col.header}」: " + g.describe(), g.tier == "safe")


def _check_totals(d: Diagnosis, sh: Sheet, t: LogicalTable):
    """K-01 / K-02 (advisory, not scored): total rows/columns and totals that do not add up."""
    heads = [c.header for c in t.columns]
    grid = [[row[j].value for j in range(len(heads))] for row in t.rows]
    for f in analyze_totals(heads, grid):
        if f.kind == "row":
            row = t.rows[f.index]
            ref = a1_range(row[0].coord[0], row[0].coord[1], row[-1].coord[0], row[-1].coord[1]) if row else ""
            if f.status == "verified":
                msg = f"合計行「{f.label}」があります(値は内訳の和と一致)。明細と同じ表にあると、集計時に二重に数えられます。"
            elif f.status == "mismatch":
                bad = "、".join(f"「{heads[j]}」{_num(a)}≠内訳の和{_num(e)}" for j, a, e in f.mismatches[:3])
                who = ""
                if f.omitted:
                    names = "・".join(f"「{_short(t.rows[k][0].value, 12)}」" for k in f.omitted)
                    who = f"{names}の行が合計に足されていない可能性があります。"
                msg = f"合計行「{f.label}」の値が内訳の和と一致しません({bad})。{who}合計範囲漏れの疑いがあります。数式の範囲を確認してください。"
            else:
                msg = f"合計・小計らしい行「{f.label}」があります(内訳の和は確認できませんでした)。"
            _add(d, "K-02" if f.status == "mismatch" else "K-01", sh.name, ref, msg)
        else:
            j = f.index
            ref = _ref(sh, t.rows[0][j].coord) if t.rows else heads[j]
            if f.status == "mismatch":
                bad = "、".join(f"{t.rows[i][j].coord[0]}行目 {_num(a)}≠{_num(e)}" for i, a, e in f.mismatches[:3])
                _add(d, "K-02", sh.name, ref, f"合計列「{heads[j]}」の一部の行が内訳の列の和と一致しません({bad})。合計範囲漏れの疑いがあります。数式の範囲を確認してください。")
            else:
                _add(d, "K-01", sh.name, ref, f"合計列「{heads[j]}」があります" + ("(値は内訳の列の和と一致)。" if f.status == "verified" else "(内訳の列の和は確認できませんでした)。"))


def _num(x: float) -> str:
    return str(int(x)) if float(x).is_integer() else f"{x:g}"


def is_key_column(kind: str, vals: list) -> bool:
    """Columns where a blank most likely means "same as above" (grouping/key columns)."""
    if kind not in ("label", "time") or not vals:
        return False
    filled = sum(1 for v in vals if not _blank(v))
    return filled / len(vals) >= 0.5


def _row_has_seireki(t: LogicalTable, coord, part) -> bool:
    if part == "header":
        return False
    for row in t.rows:
        if any(sc.coord == coord for sc in row):
            for sc in row:
                v = sc.value
                if sc.coord != coord and (hasattr(v, "year") or (isinstance(v, str) and re.match(r"^(19|20)\d{2}", v.strip()))):
                    return True
    return False


def _is_total_row(row, j) -> bool:
    return any(is_total_label(x.value) for x in row[:j + 2])


def _header_has_unit(h: str) -> bool:
    return bool(header_units(h) or re.search(r"率|割合|%|指数|[\(（\[［〔]単位", h))


def _units_from_values(vals) -> bool:
    units = {p.unit for v in vals if isinstance(v, str) and (p := parse_number_text(v)) and p.unit}
    return len(units) == 1


def _symbol_defined(sym: str, texts: list[str]) -> bool:
    for s in texts:
        if sym in s and re.search(r"秘匿|該当|皆無|不詳|なし|無し|未満|ゼロ|0|不明|調査|対象外|表章", s):
            return True
    return False

"""Find tables, titles and notes on a sheet, and build logical (header + rows) tables.

Original heuristics: values are grouped into 8-connected "islands"; titles and
notes are peeled off island edges; islands separated only by blank rows/columns
or repeating the same header (a table "folded" to fit paper) are joined back.
"""
from __future__ import annotations

import re
from collections.abc import Iterable
from dataclasses import dataclass, field
from itertools import groupby

from .textnorm import (
    SPECIAL_ONLY, UNITS, fix_spacing, identifier_header, is_date_like, is_year_like, number_text_unit,
    replace_platform_chars, zen_to_han_number_text,
)
from .workbook import Coord, Sheet, _blank

NOTE_PREFIX = re.compile(r"^\s*(?:注|※|\*|資料|出典|出所|備考|\(注|（注|調査日|作成|単位|\d+\s*[\.)）]\s*\D)")


@dataclass
class Block:
    r0: int
    c0: int
    r1: int
    c1: int
    cells: set[Coord] = field(default_factory=set)

    @property
    def nrows(self):
        return self.r1 - self.r0 + 1

    @property
    def ncols(self):
        return self.c1 - self.c0 + 1


@dataclass
class NoteItem:
    text: str
    coord: Coord
    kind: str  # タイトル / 注記 / メモ / オブジェクト


@dataclass
class TableRegion:
    block: Block
    wraps: list[Block] = field(default_factory=list)  # folded continuation blocks (same header)
    blank_rows: list[int] = field(default_factory=list)
    blank_cols: list[int] = field(default_factory=list)
    header_rows: int = 1


@dataclass
class SrcCell:
    value: object
    coord: Coord


@dataclass
class Column:
    sheet_col: int
    parts: list[str]
    raw_parts: list[object]
    unit: str
    header: str
    header_coords: list[Coord]

    @property
    def label(self) -> str:
        if self.unit and self.unit not in header_units(self.header):
            return f"{self.header}({self.unit})"
        return self.header


@dataclass
class LogicalTable:
    sheet: Sheet
    index: int
    region: TableRegion
    header_row_ids: list[int]
    columns: list[Column]
    rows: list[list[SrcCell]]
    row_ids: list[int]
    dropped_cols: list[int]
    notes_above: list = field(default_factory=list)  # notes between the previous table and this one


@dataclass
class SheetLayout:
    sheet: Sheet
    tables: list[TableRegion]
    notes: list[NoteItem]
    logical: list[LogicalTable] = field(default_factory=list)


def _islands(occ: set[Coord]) -> list[set[Coord]]:
    seen, out = set(), []
    for start in sorted(occ):
        if start in seen:
            continue
        comp, stack = set(), [start]
        seen.add(start)
        while stack:
            r, c = stack.pop()
            comp.add((r, c))
            for dr in (-1, 0, 1):
                for dc in (-1, 0, 1):
                    n = (r + dr, c + dc)
                    if n in occ and n not in seen:
                        seen.add(n)
                        stack.append(n)
        out.append(comp)
    return out


def _bbox(cells: set[Coord]) -> Block:
    rs = [r for r, _ in cells]
    cs = [c for _, c in cells]
    return Block(min(rs), min(cs), max(rs), max(cs), set(cells))


def _logical_cells(sheet: Sheet, cells: Iterable[Coord]) -> list[Coord]:
    """Collapse merged areas in a sequence of distinct physical coordinates."""
    out, merged = [], set()
    for coord in cells:
        m = sheet.merge_of(*coord)
        if m:
            coord = (m[0], m[1])
            if coord in merged:
                continue
            merged.add(coord)
        out.append(coord)
    return out


def _text(v) -> str:
    return "" if v is None else str(v)


def _peel(sheet: Sheet, cells: set[Coord], notes: list[NoteItem]) -> set[Coord]:
    cells = set(cells)
    changed = True
    while changed and cells:
        changed = False
        b = _bbox(cells)
        if b.nrows < 2:
            break
        # title rows on top: a single logical cell above a wider row
        top = sorted(c for c in cells if c[0] == b.r0)
        nxt = sorted(c for c in cells if c[0] == b.r0 + 1)
        lt, ln = _logical_cells(sheet, top), _logical_cells(sheet, nxt)
        # A sparse heading immediately above a record is still a heading.
        # Peeling it would consume the first record as the replacement header.
        heading_below = len(ln) >= 2 and _header_like(sheet, b.r0 + 1, b.c0, b.c1)
        if len(lt) == 1 and b.ncols >= 2:
            text = _text(sheet.value(*lt[0]))
            # A group centred over part of a table (e.g. B1:C1) may
            # supply a common heading when A1 is intentionally blank.
            span = sheet.merge_of(*lt[0])
            title = ((span and span[1] == b.c0 and span[3] == b.c1)
                     or is_year_like(text)
                     or re.search(r"単位\s*[:：]|調査|集計|統計|一覧|タイトル|第\d+表|^(?:参考|資料|出典|作成|※)", text))
            # A title and its unit note may occupy consecutive sparse lines.
            if len(ln) == 1 and b.nrows >= 4 and _note_kind(_text(sheet.value(*ln[0])), True) == "単位の注記":
                heading_below = _header_like(sheet, b.r0 + 2, b.c0, b.c1)
            if title and heading_below:
                notes.append(NoteItem(text, lt[0], "タイトル"))
                cells -= set(top)
                changed = True
                continue
        # sparse meta row on top (e.g. 「(単位:千人)」 … 「令和6年10月1日現在」)
        if len(lt) == 2 and len(ln) >= 3 and heading_below and all(not sheet.merge_of(*c) for c in lt) and \
                any(re.search(r"単位\s*[:：]|現在|\d年\d+月|資料|注記|※", _text(sheet.value(*c))) for c in lt):
            for c in lt:
                notes.append(NoteItem(_text(sheet.value(*c)), c, "タイトル"))
            cells -= set(top)
            changed = True
            continue
        # note rows at the bottom
        bot = sorted(c for c in cells if c[0] == b.r1)
        lb = _logical_cells(sheet, bot)
        if len(lb) == 1 and b.nrows >= 3:
            t = _text(sheet.value(*lb[0]))
            id_column = identifier_header(_text(sheet.value(b.r0, lb[0][1])))
            if isinstance(sheet.value(*lb[0]), str) and not _detail_value(t) and \
                    (NOTE_PREFIX.match(t) or (len(t) >= 12 and b.ncols >= 3 and not id_column)):
                notes.append(NoteItem(t, lb[0], "注記"))
                cells -= set(bot)
                changed = True
                continue
        # memo column glued to the right edge (no header, few text values)
        right = sorted(c for c in cells if c[1] == b.c1)
        if b.ncols >= 3 and b.nrows >= 4 and (b.r0, b.c1) not in cells and not sheet.merge_of(b.r0, b.c1):
            vals = [sheet.value(*c) for c in right]
            if len(right) <= max(1, b.nrows // 4) and all(isinstance(v, str) and not _detail_value(v) for v in vals):
                for c in right:
                    notes.append(NoteItem(_text(sheet.value(*c)), c, "メモ"))
                cells -= set(right)
                changed = True
    return cells


def _row_vals(sheet: Sheet, r: int, c0: int, c1: int) -> list[str]:
    return [fix_spacing(_text(sheet.value(r, c))) for c in range(c0, c1 + 1)]


def _detail_value(v) -> bool:
    """Evidence of a record, independent of safe numeric conversion."""
    if _blank(v) or is_year_like(v):
        return False
    if not isinstance(v, str):
        return True
    t = v.strip()
    return (t.startswith("=") or bool(SPECIAL_ONLY.fullmatch(t))
            or number_text_unit(t) is not None or is_date_like(t))


def _header_like(sheet: Sheet, r: int, c0: int, c1: int) -> bool:
    vals = [sheet.value(r, c) for c in range(c0, c1 + 1)]
    return sum(not _blank(v) for v in vals) >= 2 and not any(_detail_value(v) for v in vals)


def _subheading(sheet: Sheet, b: Block, r: int) -> bool:
    """Only consume a second header with evidence tying it to its parent."""
    cols = range(b.c0, b.c1 + 1)
    lower = [sheet.value(r, c) for c in cols]
    # Count merges spanning the boundary, never one starting on a data row.
    vertical = any((m := sheet.merge_of(r, c)) and m[0] < r for c in cols)
    if any(_detail_value(v) and not (vertical and SPECIAL_ONLY.fullmatch(_text(v))) for v in lower):
        return False
    if vertical:
        return True
    upper = [sheet.value(r - 1, c) for c in cols]
    unit_row = _text(lower[0]).strip() == "単位"
    stable_stub = _blank(lower[0]) or lower[0] == upper[0] or _blank(upper[0])
    if not stable_stub and any(is_year_like(v) for v in lower):
        return False
    labels = [(i, v) for i, v in enumerate(lower) if not _blank(v) and v != upper[i]]
    units = [v for i, v in labels if i or not unit_row]
    if (unit_row or stable_stub) and units and all(unit_of_part(str(v)) for v in units):
        return True
    # A repeated measure below separate years is also a common two-row header.
    if stable_stub and len(labels) >= 2 and all(is_year_like(upper[i]) and not is_year_like(v) for i, v in labels):
        if len({_text(v) for _, v in labels}) == 1 or all(header_units(str(v)) for _, v in labels):
            return True
    # A shared heading can be merged, repeated or centred over blank cells.
    for j in range(1, len(upper)):
        if _blank(upper[j - 1]) or (not _blank(upper[j]) and upper[j - 1] != upper[j]):
            continue
        if _blank(lower[j - 1]) or _blank(lower[j]) or lower[j - 1] == lower[j]:
            continue
        m = sheet.merge_of(r - 1, b.c0 + j)
        if stable_stub or (m and m[1] < b.c0 + j):
            return True
    return False


def header_row_count(sheet: Sheet, b: Block) -> int:
    n = 1
    while n < min(4, b.nrows - 1) and _subheading(sheet, b, b.r0 + n):
        n += 1
    return n


def ambiguous_first_row(t: LogicalTable) -> bool:
    """A row of labels/blanks ahead of numeric records needs human review."""
    return (len(t.rows) > 1 and not any(_detail_value(c.value) for c in t.rows[0])
            and any(_detail_value(c.value) for row in t.rows[1:4] for c in row))


def analyze_layout(sheet: Sheet) -> SheetLayout:
    notes: list[NoteItem] = []
    tables: list[TableRegion] = []
    for isl in _islands(sheet.occupied()):
        core = _peel(sheet, isl, notes)
        if not core:
            continue
        b = _bbox(core)
        # Group once. Scanning every occupied cell for each row makes
        # boundary detection quadratic even on a plain rectangular table.
        ordered = sorted(core)
        logical = _logical_cells(sheet, ordered)
        multi_rows = sum(len(_logical_cells(sheet, row)) >= 2
                         for _, row in groupby(ordered, key=lambda cell: cell[0]))
        sparse_header = (b.nrows == 2 and multi_rows == 1 and
                         any(_detail_value(sheet.value(b.r1, c)) for c in range(b.c0, b.c1 + 1)))
        if b.nrows >= 2 and b.ncols >= 2 and len(logical) >= 3 and (multi_rows >= 2 or sparse_header):
            tables.append(TableRegion(b))
        else:
            for c in logical:
                notes.append(NoteItem(_text(sheet.value(*c)), c, "注記" if NOTE_PREFIX.match(_text(sheet.value(*c))) else "メモ"))
    for ob in sheet.objects:
        notes.append(NoteItem(ob.text, (ob.row or 0, ob.col or 0), f"オブジェクト({ob.kind})"))
    tables = _join(sheet, tables)
    for t in tables:
        t.header_rows = header_row_count(sheet, t.block)
    for n in notes:
        if not n.kind.startswith("オブジェクト"):
            above = any(0 < t.block.r0 - n.coord[0] <= 3 for t in tables)
            n.kind = _note_kind(n.text, above)
    lay = SheetLayout(sheet, tables, sorted(notes, key=lambda n: n.coord))
    lay.logical = [build_logical(sheet, i, t) for i, t in enumerate(tables)]
    prev_end = 0
    for lt in lay.logical:
        b = lt.region.block
        lt.notes_above = [n for n in lay.notes if prev_end < n.coord[0] < b.r0 and not n.kind.startswith("オブジェクト")]
        prev_end = max([b.r1] + [w.r1 for w in lt.region.wraps])
    return lay


def _note_kind(text: str, above: bool) -> str:
    t = str(text).strip()
    if re.match(r"^(資料|出典|出所)", t):
        return "出典"
    if "単位" in t:
        return "単位の注記"
    if re.match(r"^(注|※|\*|\(注|（注)", t):
        return "注記"
    return "タイトル" if above else "メモ"


def _join(sheet: Sheet, tables: list[TableRegion]) -> list[TableRegion]:
    changed = True
    while changed:
        changed = False
        tables.sort(key=lambda t: (t.block.r0, t.block.c0))
        for i, A in enumerate(tables):
            for j, B in enumerate(tables):
                if i == j:
                    continue
                a, b = A.block, B.block
                head_a = _row_vals(sheet, a.r0, a.c0, a.c1)
                # A fold must repeat every heading row. Otherwise skipping
                # A's header height on B can discard B's first record.
                beside = b.r0 == a.r0 and 1 <= b.c0 - a.c1 - 1 <= 3 and b.ncols == a.ncols
                below = b.c0 == a.c0 and b.c1 == a.c1 and 1 <= b.r0 - a.r1 - 1 <= 3
                if (beside or below) and sum(bool(x) for x in head_a) >= 2 and _row_vals(sheet, b.r0, b.c0, b.c1) == head_a:
                    n = header_row_count(sheet, a)
                    if n != header_row_count(sheet, b) or any(
                            _row_vals(sheet, a.r0 + i, a.c0, a.c1) != _row_vals(sheet, b.r0 + i, b.c0, b.c1)
                            for i in range(1, n)):
                        continue
                    A.wraps.append(b)
                    A.wraps.extend(B.wraps)
                    tables.pop(j)
                    changed = True
                    break
                # touching/overlapping boxes (holes in the data split 8-connected islands)
                if b.c0 >= a.c0 and b.c1 <= a.c1 and a.r0 <= b.r0 <= a.r1 + 1 and not A.wraps and not B.wraps:
                    A.block = Block(a.r0, a.c0, max(a.r1, b.r1), a.c1, a.cells | b.cells)
                    A.blank_rows += B.blank_rows
                    A.blank_cols += B.blank_cols
                    tables.pop(j)
                    changed = True
                    break
                # spacer columns inside one table
                if b.r0 == a.r0 and b.r1 == a.r1 and 1 <= b.c0 - a.c1 - 1 <= 2 and not A.wraps and not B.wraps:
                    A.blank_cols += list(range(a.c1 + 1, b.c0)) + B.blank_cols
                    A.blank_rows += B.blank_rows
                    A.block = Block(a.r0, a.c0, a.r1, b.c1, a.cells | b.cells)
                    tables.pop(j)
                    changed = True
                    break
                # blank rows inside one table
                if b.c0 >= a.c0 and b.c1 <= a.c1 and 1 <= b.r0 - a.r1 - 1 <= 2 and not A.wraps and not B.wraps \
                        and not _header_like(sheet, b.r0, a.c0, a.c1) \
                        and len(_logical_cells(sheet, [(b.r0, c) for c in range(b.c0, b.c1 + 1) if (b.r0, c) in b.cells])) >= 2:
                    A.blank_rows += list(range(a.r1 + 1, b.r0)) + B.blank_rows
                    A.blank_cols += B.blank_cols
                    A.block = Block(a.r0, a.c0, b.r1, a.c1, a.cells | b.cells)
                    tables.pop(j)
                    changed = True
                    break
            if changed:
                break
    return tables


_UNIT_PART = re.compile(r"^[\(（\[［〔]?\s*(?:単位\s*[:：]?\s*)?(?P<u>" + "|".join(re.escape(u) for u in sorted(UNITS, key=len, reverse=True)) + r")\s*[\)）\]］〕]?$")


def unit_of_part(s: str) -> str | None:
    m = _UNIT_PART.match(zen_to_han_number_text(s).strip())
    return replace_platform_chars(m.group("u")) if m else None


def header_units(header: str) -> set[str]:
    """Only explicit units count. A parenthesis can also name a second measure."""
    parts = re.findall(r"[\(（\[［〔【]([^)）\]］〕】]+)[)）\]］〕】]", header)
    units = {u for part in parts if (u := unit_of_part(part))}
    if header.endswith(("%", "％")):
        units.add("%")
    return units


def note_unit(t: LogicalTable) -> str:
    units = set()
    for note in t.notes_above:
        for part in re.findall(r"単位\s*:\s*([^\s)、,]+)", zen_to_han_number_text(note.text)):
            if u := unit_of_part(part):
                units.add(u)
    return units.pop() if len(units) == 1 else ""


def clean_header_part(v) -> str:
    if v is None:
        return ""
    from .textnorm import to_iso_if_date, wareki_to_seireki
    v = to_iso_if_date(v)
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    s = replace_platform_chars(fix_spacing(str(v)))
    s = s.replace("（", "(").replace("）", ")").replace("％", "%")
    w = wareki_to_seireki(s)
    return w or s


def build_logical(sheet: Sheet, index: int, reg: TableRegion) -> LogicalTable:
    b = reg.block
    hrows = list(range(b.r0, b.r0 + reg.header_rows))
    # forward-fill blank upper header cells to the right (visual "centre across")
    grid = {(r, c): sheet.value(r, c) for r in hrows for c in range(b.c0, b.c1 + 1)}
    for r in hrows[:-1]:
        for c in range(b.c0 + 1, b.c1 + 1):
            below = [grid[(rr, c)] for rr in hrows if rr > r]
            if _blank(grid[(r, c)]) and not _blank(grid[(r, c - 1)]) and any(not _blank(x) for x in below) \
                    and c - 1 not in reg.blank_cols:
                left_below = [grid[(rr, c - 1)] for rr in hrows if rr > r]
                if any(not _blank(x) for x in left_below):
                    grid[(r, c)] = grid[(r, c - 1)]
    blocks = [b] + reg.wraps
    data_rows: list[tuple[Block, int]] = []
    for blk in blocks:
        start = blk.r0 + reg.header_rows
        for r in range(start, blk.r1 + 1):
            if all(_blank(sheet.value(r, c)) for c in range(blk.c0, blk.c1 + 1)):
                if r not in reg.blank_rows and blk is b:
                    reg.blank_rows.append(r)
                continue
            data_rows.append((blk, r))
    columns, dropped = [], []
    for off in range(b.ncols):
        c = b.c0 + off
        raw_parts = [grid[(r, c)] for r in hrows]
        parts, unit = [], ""
        for p in raw_parts:
            s = clean_header_part(p)
            if not s or (s == "単位" and parts and c == b.c0):
                continue
            u = unit_of_part(s)
            if u:
                unit = u
                continue
            if not parts or parts[-1] != s:
                parts.append(s)
        has_data = any(not _blank(sheet.value(r, blk.c0 + off)) for blk, r in data_rows)
        if not parts and not unit and not has_data:
            dropped.append(c)
            if c not in reg.blank_cols:
                reg.blank_cols.append(c)
            continue
        header = "_".join(parts)
        columns.append(Column(c, parts, raw_parts, unit, header, [(r, c) for r in hrows]))
    rows, row_ids = [], []
    for blk, r in data_rows:
        row = []
        for col in columns:
            cc = blk.c0 + (col.sheet_col - b.c0)
            row.append(SrcCell(sheet.value(r, cc), (r, cc)))
        rows.append(row)
        row_ids.append(r)
    reg.blank_rows.sort()
    reg.blank_cols.sort()
    return LogicalTable(sheet, index, reg, hrows, columns, rows, row_ids, dropped)

"""Find tables, titles and notes on a sheet, and build logical (header + rows) tables.

Original heuristics: values are grouped into 8-connected "islands"; titles and
notes are peeled off island edges; islands separated only by blank rows/columns
or repeating the same header (a table "folded" to fit paper) are joined back.
"""
from __future__ import annotations

import re
from dataclasses import dataclass, field

from .textnorm import (
    UNITS, fix_spacing, is_number_like, is_year_like, replace_platform_chars, zen_to_han_number_text,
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


def _logical_cells(sheet: Sheet, cells: list[Coord]) -> list[Coord]:
    """Collapse merged areas to their top-left cell."""
    out = []
    for r, c in cells:
        m = sheet.merge_of(r, c)
        tl = (m[0], m[1]) if m else (r, c)
        if tl not in out:
            out.append(tl)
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
        wider_below = any(len(_logical_cells(sheet, sorted(c for c in cells if c[0] == r))) >= 2
                          for r in range(b.r0 + 1, min(b.r1, b.r0 + 4) + 1))
        if len(lt) == 1 and b.ncols >= 2 and (len(ln) >= 2 or (wider_below and b.nrows >= 3)):
            notes.append(NoteItem(_text(sheet.value(*lt[0])), lt[0], "タイトル"))
            cells -= set(top)
            changed = True
            continue
        # sparse meta row on top (e.g. 「(単位:千人)」 … 「令和6年10月1日現在」)
        if 1 <= len(lt) <= 2 and len(ln) >= 3 and all(not sheet.merge_of(*c) for c in lt) and \
                any(re.search(r"単位|現在|年|月|資料|注|※", _text(sheet.value(*c))) for c in lt):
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
            if isinstance(sheet.value(*lb[0]), str) and (NOTE_PREFIX.match(t) or (len(t) >= 12 and b.ncols >= 3)):
                notes.append(NoteItem(t, lb[0], "注記"))
                cells -= set(bot)
                changed = True
                continue
        # memo column glued to the right edge (no header, few text values)
        right = sorted(c for c in cells if c[1] == b.c1)
        if b.ncols >= 3 and b.nrows >= 4 and (b.r0, b.c1) not in cells and not sheet.merge_of(b.r0, b.c1):
            vals = [sheet.value(*c) for c in right]
            if len(right) <= max(1, b.nrows // 4) and all(isinstance(v, str) and not is_number_like(v) for v in vals):
                for c in right:
                    notes.append(NoteItem(_text(sheet.value(*c)), c, "メモ"))
                cells -= set(right)
                changed = True
    return cells


def _row_vals(sheet: Sheet, r: int, c0: int, c1: int) -> list[str]:
    return [fix_spacing(_text(sheet.value(r, c))) for c in range(c0, c1 + 1)]


def _header_like(sheet: Sheet, r: int, c0: int, c1: int) -> bool:
    vals = [sheet.value(r, c) for c in range(c0, c1 + 1)]
    vals = [v for v in vals if not _blank(v)]
    if len(vals) < 2:
        return False
    return all(isinstance(v, str) and not is_number_like(v) for v in vals) or _years_row(vals)


def _years_row(vals) -> bool:
    nums = [v for v in vals if is_number_like(v)]
    return len(nums) >= 2 and all(is_year_like(v) for v in nums)


def _is_data_row(sheet: Sheet, r: int, c0: int, c1: int) -> bool:
    vals = [sheet.value(r, c) for c in range(c0 + 1, c1 + 1)]
    vals = [v for v in vals if not _blank(v)]
    if not any(is_number_like(v) for v in vals):
        return False
    return not _years_row(vals)


def header_row_count(sheet: Sheet, b: Block) -> int:
    n = 0
    hit_data = False
    for r in range(b.r0, min(b.r1, b.r0 + 4) + 1):
        if all(_blank(sheet.value(r, c)) for c in range(b.c0, b.c1 + 1)):
            break
        if _is_data_row(sheet, r, b.c0, b.c1):
            hit_data = True
            break
        n += 1
    if n == 0 or n > b.nrows - 1 or not hit_data:  # no numeric row at all (all-text table): one header row
        n = 1
    for m in sheet.merged:
        if m[0] == b.r0 and b.c0 <= m[1] <= b.c1:
            n = max(n, min(m[2] - b.r0 + 1, 4))
    return min(n, max(1, b.nrows - 1))


def analyze_layout(sheet: Sheet) -> SheetLayout:
    notes: list[NoteItem] = []
    tables: list[TableRegion] = []
    for isl in _islands(sheet.occupied()):
        core = _peel(sheet, isl, notes)
        if not core:
            continue
        b = _bbox(core)
        multi_rows = sum(1 for r in range(b.r0, b.r1 + 1)
                         if len(_logical_cells(sheet, sorted(c for c in core if c[0] == r))) >= 2)
        if b.nrows >= 2 and b.ncols >= 2 and len(_logical_cells(sheet, sorted(core))) >= 3 and multi_rows >= 2:
            tables.append(TableRegion(b))
        else:
            for c in _logical_cells(sheet, sorted(core)):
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
                # folded table: same header repeated -> continuation
                if b.r0 == a.r0 and 1 <= b.c0 - a.c1 - 1 <= 3 and b.ncols == a.ncols \
                        and _row_vals(sheet, b.r0, b.c0, b.c1) == head_a and sum(1 for x in head_a if x) >= 2:
                    A.wraps.append(b)
                    A.wraps.extend(B.wraps)
                    tables.pop(j)
                    changed = True
                    break
                if b.c0 == a.c0 and b.c1 == a.c1 and 1 <= b.r0 - a.r1 - 1 <= 3 \
                        and _row_vals(sheet, b.r0, b.c0, b.c1) == head_a and sum(1 for x in head_a if x) >= 2:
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
    return m.group("u") if m else None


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
            if not s:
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

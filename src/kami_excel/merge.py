"""Combine several same-format files/sheets into one tidy table with a source column.

Every input goes through the same fix pipeline first (so a wide 2021 file and a wide 2022 file both become
long tables with a 「時点」 column and can be stacked).  Tables are merged only when their column names are
identical (order-insensitive after Unicode NFKC and space removal); everything else is kept apart and
reported as 要確認, because guessing a column mapping is how data silently gets corrupted.
Original implementation.
"""
from __future__ import annotations

import re
import unicodedata
from dataclasses import dataclass
from pathlib import Path

from .fixer import Change, FixResult, OutCell, OutTable, _Fixer, build_tables, write_result
from .workbook import Book

SOURCE_FILE = "出典ファイル"
SOURCE_SHEET = "出典シート"
_EXTS = {".xlsx", ".xlsm", ".xls", ".csv", ".tsv"}


def expand_paths(items) -> list[Path]:
    """Files as given; a directory contributes its spreadsheet/CSV files (sorted, non-recursive)."""
    out: list[Path] = []
    for it in items:
        p = Path(it)
        if p.is_dir():
            out += sorted(q for q in p.iterdir() if q.suffix.lower() in _EXTS and not q.name.startswith(("~$", ".")) and "_tidy" not in q.stem)
        else:
            out.append(p)
    return out


def _sig(h: str) -> str:
    return re.sub(r"[\s\u3000]+", "", unicodedata.normalize("NFKC", h or ""))


@dataclass
class MergeResult(FixResult):
    groups: int = 0
    unmerged: int = 0


def merge_files(paths, out_dir, stem: str = "merged", drop_hidden: bool = False, melt: bool = True, write_csv: bool = True,
                notes: str = "sheet", variants: str = "safe", totals: str = "flag") -> MergeResult:
    paths = expand_paths(paths)
    if len(paths) < 2:
        raise ValueError("結合するファイルを2つ以上指定してください(フォルダも指定できます)")
    changes: list[Change] = []
    warnings: list[Change] = []
    notes_rows: list[tuple] = []
    items: list[tuple[str, OutTable]] = []
    for p in paths:
        fx, tables, nr = build_tables(p, drop_hidden, melt, variants, totals)
        for c in fx.changes:
            c.sheet = f"{p.name}/{c.sheet}" if c.sheet else p.name
        for c in fx.warnings:
            c.sheet = f"{p.name}/{c.sheet}" if c.sheet else p.name
        changes += fx.changes
        warnings += fx.warnings
        notes_rows += [(f"{p.name}/{a}", b, c_, d) for a, b, c_, d in nr]
        items += [(p.name, tb) for tb in tables if tb.rows]
    if not items:
        raise ValueError("結合できる表が見つかりませんでした")
    # group by column-name set
    groups: dict[frozenset, list[tuple[str, OutTable]]] = {}
    for name, tb in items:
        groups.setdefault(frozenset(_sig(h) for h in tb.headers), []).append((name, tb))
    out_tables: list[OutTable] = []
    n_merged_groups = 0
    unmerged = 0
    for gi, (key, members) in enumerate(sorted(groups.items(), key=lambda kv: -len(kv[1])), start=1):
        base = members[0][1]
        if len(members) == 1:
            name, tb = members[0]
            unmerged += 1
            out_tables.append(OutTable(f"{Path(name).stem}_{tb.name}"[:31], list(tb.headers), tb.rows, tb.source))
            warnings.append(Change("MERGE", name, tb.source, "他のファイルと列名が一致しないため結合せず、別シートに残した(要確認)",
                                   "列: " + "、".join(tb.headers[:8]), ""))
            continue
        n_merged_groups += 1
        order = {_sig(h): i for i, h in enumerate(base.headers)}
        headers = [SOURCE_FILE, SOURCE_SHEET] + list(base.headers)
        rows = []
        for name, tb in members:
            idx = {_sig(h): j for j, h in enumerate(tb.headers)}
            for r in tb.rows:
                rows.append([OutCell(name), OutCell(tb.source)] + [r[idx[_sig(h)]] for h in base.headers])
            changes.append(Change("MERGE", name, tb.source, f"{len(tb.rows)}行を結合表「結合{'' if n_merged_groups == 1 else n_merged_groups}」に追加(出典列を付与)", "", ""))
            if [_sig(h) for h in tb.headers] != [_sig(h) for h in base.headers]:
                changes.append(Change("MERGE", name, tb.source, "列の並びが違うため、最初の表の並びに合わせた", "", ""))
        tbl = OutTable(f"結合{'' if n_merged_groups == 1 else n_merged_groups}", headers, rows, "結合")
        # spelling variants can now be seen across files
        if variants != "off":
            fx2 = _Fixer(Book("", "xlsx", []), False, False, variants, totals)
            fx2._variants(tbl)
            for c in fx2.changes:
                c.sheet = "結合"
            for c in fx2.warnings:
                c.sheet = "結合"
            changes += fx2.changes
            warnings += fx2.warnings
        out_tables.append(tbl)
    r = write_result(out_tables, notes_rows, changes, warnings, out_dir, stem, write_csv, notes)
    return MergeResult(r.xlsx, r.csvs, r.changes_csv, r.tables, r.notes, r.changes, r.warnings, n_merged_groups, unmerged)

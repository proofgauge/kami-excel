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
from collections import Counter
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
            out += sorted(q for q in p.iterdir() if q.is_file() and q.suffix.lower() in _EXTS and not q.name.startswith(("~$", ".")) and "_tidy" not in q.stem)
        else:
            out.append(p)
    return out


def _sig(h: str) -> str:
    return re.sub(r"[\s\u3000]+", "", unicodedata.normalize("NFKC", h or ""))


def _source_headers(headers: list[str]) -> list[str]:
    used = {_sig(h) for h in headers}
    result = []
    for label in (SOURCE_FILE, SOURCE_SHEET):
        candidate = label
        suffix = 2
        while _sig(candidate) in used:
            candidate = f"{label}_{suffix}"
            suffix += 1
        used.add(_sig(candidate))
        result.append(candidate)
    return result


@dataclass
class MergeResult(FixResult):
    groups: int = 0
    unmerged: int = 0


def merge_files(paths, out_dir, stem: str = "merged", drop_hidden: bool = False, melt: bool = True, write_csv: bool = True,
                notes: str = "sheet", variants: str = "safe", totals: str = "flag") -> MergeResult:
    paths = list(paths)
    if any(Path(p).is_dir() and Path(p).resolve() == Path(out_dir).resolve() for p in paths):
        raise ValueError("入力フォルダと出力フォルダを分けてください。前回の出力が結合に混ざる可能性があります")
    paths = expand_paths(paths)
    if len(paths) < 2:
        raise ValueError("結合するファイルを2つ以上指定してください(フォルダも指定できます)")
    duplicate = next((name for name, n in Counter(p.name for p in paths).items() if n > 1), None)
    if duplicate:
        raise ValueError(f"同名の入力「{duplicate}」があり出典を区別できません。ファイル名または指定の重複を確認してください")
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
    # Matching sets are only sufficient when every label maps to *one*
    # column. Keep ambiguous inputs out of the grouping altogether.
    groups: dict[tuple[str, frozenset[str]], list[tuple[str, OutTable]]] = {}
    separate: list[tuple[str, OutTable, str]] = []
    for name, tb in items:
        keys = [_sig(h) for h in tb.headers]
        duplicate = next((h for h, n in Counter(keys).items() if n > 1), None)
        if tb.merge_blocker:
            separate.append((name, tb, tb.merge_blocker))
        elif duplicate is not None:
            labels = "、".join(f"「{h}」" for h in tb.headers if _sig(h) == duplicate)
            separate.append((name, tb, f"空白・全角半角などの違いを除くと{labels}が重複します"))
        else:
            # Totals intentionally separated from details must stay separate,
            # even if the two tables have identical headers.
            groups.setdefault((tb.role, frozenset(keys)), []).append((name, tb))

    out_tables: list[OutTable] = []
    n_merged_groups = 0
    for members in sorted(groups.values(), key=len, reverse=True):
        base = members[0][1]
        if len(members) == 1:
            separate.append((*members[0], "同じ種類・項目名の表が他にありません"))
            continue
        n_merged_groups += 1
        role = {"data": "", "total_rows": "_合計行", "total_columns": "_合計列"}[base.role]
        table_name = f"結合{'' if n_merged_groups == 1 else n_merged_groups}{role}"
        provenance = _source_headers(base.headers)
        if provenance != [SOURCE_FILE, SOURCE_SHEET]:
            changes.append(Change("MERGE", table_name, "", "既存列と重ならないよう出典列に番号を付けた",
                                  "、".join((SOURCE_FILE, SOURCE_SHEET)), "、".join(provenance)))
        headers = provenance + list(base.headers)
        rows = []
        for name, tb in members:
            idx = {_sig(h): j for j, h in enumerate(tb.headers)}
            order = [idx[_sig(h)] for h in base.headers]
            for r in tb.rows:
                rows.append([OutCell(name), OutCell(tb.source)] + [r[j] for j in order])
            changes.append(Change("MERGE", name, tb.source, f"{len(tb.rows)}行を結合表「{table_name}」に追加(出典列を付与)", "", ""))
            if order != list(range(len(order))):
                changes.append(Change("MERGE", name, tb.source, "列の並びが違うため、最初の表の並びに合わせた", "", ""))
        tbl = OutTable(table_name, headers, rows, table_name, role=base.role)
        # spelling variants can now be seen across files
        if variants != "off":
            fx2 = _Fixer(Book("", "xlsx", []), False, False, variants, totals)
            fx2._variants(tbl, skip_columns=2)
            changes += fx2.changes
            warnings += fx2.warnings
        out_tables.append(tbl)
    for name, tb, reason in separate:
        tb.name = f"{Path(name).stem}_{tb.name}"[:31]
        out_tables.append(tb)
        warnings.append(Change("MERGE", name, tb.source,
                               f"{reason}。結合せず別シートに残しました。項目名を確認してください",
                               "列: " + "、".join(tb.headers[:8]), ""))
    r = write_result(out_tables, notes_rows, changes, warnings, out_dir, stem, write_csv, notes, inputs=paths)
    return MergeResult(r.xlsx, r.csvs, r.changes_csv, r.tables, r.notes, r.changes, r.warnings, n_merged_groups, len(separate))

"""Read .xlsx/.xlsm/.csv into a simple in-memory grid (original implementation)."""
from __future__ import annotations

import csv
import io
import posixpath
import re
import zipfile
from dataclasses import dataclass, field
from pathlib import Path
from xml.etree import ElementTree as ET

from openpyxl import load_workbook
from openpyxl.utils import column_index_from_string, get_column_letter

Coord = tuple[int, int]  # (row, col), 1-based


def a1(r: int, c: int) -> str:
    return f"{get_column_letter(c)}{r}"


def a1_range(r0: int, c0: int, r1: int, c1: int) -> str:
    return a1(r0, c0) if (r0, c0) == (r1, c1) else f"{a1(r0, c0)}:{a1(r1, c1)}"


@dataclass
class DrawingObject:
    kind: str  # 図形 / 画像 / グラフ / コネクタ
    text: str
    row: int | None
    col: int | None


@dataclass
class Sheet:
    name: str
    values: dict[Coord, object] = field(default_factory=dict)  # formula cells hold the formula text
    cached: dict[Coord, object] = field(default_factory=dict)  # cached results of formula cells
    formulas: set[Coord] = field(default_factory=set)
    merged: list[tuple[int, int, int, int]] = field(default_factory=list)
    hidden_rows: set[int] = field(default_factory=set)
    hidden_cols: set[int] = field(default_factory=set)
    col_widths: dict[int, float] = field(default_factory=dict)
    fills: dict[Coord, str] = field(default_factory=dict)
    bold: set[Coord] = field(default_factory=set)
    font_colors: dict[Coord, str] = field(default_factory=dict)
    objects: list[DrawingObject] = field(default_factory=list)
    csv_multiline: list[int] = field(default_factory=list)  # CSV records spanning lines
    csv_bad_width: list[int] = field(default_factory=list)  # CSV rows whose field count differs
    number_formats: dict[Coord, str] = field(default_factory=dict)  # non-General formats of numeric cells
    is_metadata: bool = False

    _merge_index: dict[Coord, tuple[int, int, int, int]] | None = None

    def merge_of(self, r: int, c: int):
        if self._merge_index is None:
            idx = {}
            for m in self.merged:
                r0, c0, r1, c1 = m
                for rr in range(r0, r1 + 1):
                    for cc in range(c0, c1 + 1):
                        idx[(rr, cc)] = m
            self._merge_index = idx
        return self._merge_index.get((r, c))

    def raw(self, r: int, c: int):
        return self.values.get((r, c))

    def value(self, r: int, c: int):
        """Effective value: merged areas repeat the top-left value; formulas give the cached value if any."""
        m = self.merge_of(r, c)
        if m:
            r, c = m[0], m[1]
        if (r, c) in self.formulas:
            v = self.cached.get((r, c))
            return v if v is not None else self.values.get((r, c))
        return self.values.get((r, c))

    def occupied(self) -> set[Coord]:
        occ = {k for k, v in self.values.items() if not _blank(v)}
        for r0, c0, r1, c1 in self.merged:
            if not _blank(self.values.get((r0, c0))):
                occ.update((r, c) for r in range(r0, r1 + 1) for c in range(c0, c1 + 1))
        return occ


def _blank(v) -> bool:
    return v is None or (isinstance(v, str) and v.strip(" \u3000\t\r\n") == "")


@dataclass
class Book:
    path: str
    fmt: str  # xlsx | csv | other
    sheets: list[Sheet]
    read_error: str = ""


METADATA_SHEET_NAMES = {"注記", "注記・メタデータ", "メタデータ", "凡例", "README", "readme", "notes", "Notes"}


def read_book(path: str | Path) -> Book:
    p = Path(path)
    ext = p.suffix.lower()
    if ext in (".xlsx", ".xlsm"):
        try:
            return _read_xlsx(p)
        except FileNotFoundError:
            raise
        except Exception as e:  # not a zip (corrupt, or a password-protected file: Office encrypts into a non-zip container)
            return Book(str(p), "other", [], read_error=f"{ext} を開けませんでした(壊れているか、パスワード付きの可能性があります): {type(e).__name__}")
    if ext == ".xls":
        return _read_xls(p)
    if ext in (".csv", ".tsv", ".txt"):
        return _read_csv(p, "\t" if ext == ".tsv" else ",")
    return Book(str(p), "other", [], read_error=f"{ext or '拡張子なし'} は読み込めません")


def _read_xls(p: Path) -> Book:
    """Legacy .xls via xlrd (BSD).  xlrd exposes cached values only, so formulas cannot be detected."""
    try:
        import xlrd
    except ImportError:  # pragma: no cover
        return Book(str(p), "other", [], read_error=".xls の読み込みには xlrd が必要です (pip install xlrd)")
    try:
        wb = xlrd.open_workbook(str(p), formatting_info=True)
    except Exception as e:  # corrupt / encrypted / actually an xlsx or html renamed to .xls
        head = p.read_bytes()[:4]
        if head[:2] == b"PK":
            return _read_xlsx(p)
        return Book(str(p), "other", [], read_error=f".xls を開けませんでした: {e}")
    sheets = []
    for ws in wb.sheets():
        sh = Sheet(ws.name, is_metadata=ws.name in METADATA_SHEET_NAMES)
        for r in range(ws.nrows):
            for c in range(ws.ncols):
                ty = ws.cell_type(r, c)
                v = ws.cell_value(r, c)
                if ty in (xlrd.XL_CELL_EMPTY, xlrd.XL_CELL_BLANK):
                    pass
                elif ty == xlrd.XL_CELL_DATE:
                    try:
                        v = xlrd.xldate.xldate_as_datetime(v, wb.datemode)
                    except Exception:
                        pass
                    sh.values[(r + 1, c + 1)] = v
                elif ty == xlrd.XL_CELL_BOOLEAN:
                    sh.values[(r + 1, c + 1)] = bool(v)
                elif ty == xlrd.XL_CELL_ERROR:
                    sh.values[(r + 1, c + 1)] = xlrd.error_text_from_code.get(v, "#ERR")
                elif ty == xlrd.XL_CELL_NUMBER:
                    sh.values[(r + 1, c + 1)] = int(v) if float(v).is_integer() and abs(v) < 1e15 else v
                else:
                    sh.values[(r + 1, c + 1)] = v
                if ty in (xlrd.XL_CELL_EMPTY,):
                    continue
                xf = wb.xf_list[ws.cell_xf_index(r, c)]
                font = wb.font_list[xf.font_index]
                if font.bold:
                    sh.bold.add((r + 1, c + 1))
                if xf.background.fill_pattern == 1:
                    rgb = wb.colour_map.get(xf.background.pattern_colour_index)
                    if rgb and rgb not in ((255, 255, 255), (0, 0, 0)):
                        sh.fills[(r + 1, c + 1)] = "%02X%02X%02X" % rgb
                if ty == xlrd.XL_CELL_NUMBER:
                    fmt = wb.format_map.get(xf.format_key)
                    if fmt is not None and fmt.format_str not in ("General", "@"):
                        sh.number_formats[(r + 1, c + 1)] = fmt.format_str
        for r0, r1, c0, c1 in ws.merged_cells:
            sh.merged.append((r0 + 1, c0 + 1, r1, c1))
        for r, info in ws.rowinfo_map.items():
            if info.hidden:
                sh.hidden_rows.add(r + 1)
        for c, info in ws.colinfo_map.items():
            if info.hidden:
                sh.hidden_cols.add(c + 1)
            if info.width:
                sh.col_widths[c + 1] = info.width / 256
        sheets.append(sh)
    return Book(str(p), "xls", sheets)


def _rgb(color) -> str | None:
    try:
        if color is None or color.type != "rgb":
            return None
        v = color.rgb
        if not isinstance(v, str):
            return None
        v = v[-6:].upper()
        return None if v in ("FFFFFF", "000000") else v
    except Exception:
        return None


def _read_xlsx(p: Path) -> Book:
    wb = load_workbook(p, data_only=False)
    wb_cached = load_workbook(p, data_only=True)
    objects = _drawing_objects(p)
    sheets = []
    for ws in wb.worksheets:
        wsc = wb_cached[ws.title]
        sh = Sheet(ws.title, is_metadata=ws.title in METADATA_SHEET_NAMES)
        for row in ws.iter_rows():
            for cell in row:
                if cell.__class__.__name__ == "MergedCell":
                    continue
                v = cell.value
                coord = (cell.row, cell.column)
                if v is not None:
                    sh.values[coord] = v
                    if cell.data_type == "f" or (isinstance(v, str) and v.startswith("=")):
                        sh.formulas.add(coord)
                        sh.cached[coord] = wsc.cell(cell.row, cell.column).value
                if isinstance(v, (int, float)) and not isinstance(v, bool) and cell.number_format not in ("General", "@"):
                    sh.number_formats[coord] = cell.number_format
                if cell.fill is not None and cell.fill.fill_type == "solid":
                    rgb = _rgb(cell.fill.fgColor)
                    if rgb:
                        sh.fills[coord] = rgb
                if cell.font is not None:
                    if cell.font.b:
                        sh.bold.add(coord)
                    rgb = _rgb(cell.font.color)
                    if rgb:
                        sh.font_colors[coord] = rgb
        for mr in ws.merged_cells.ranges:
            sh.merged.append((mr.min_row, mr.min_col, mr.max_row, mr.max_col))
        for r, dim in ws.row_dimensions.items():
            if dim.hidden:
                sh.hidden_rows.add(r)
        for key, dim in ws.column_dimensions.items():
            lo = dim.min or column_index_from_string(key)
            hi = dim.max or lo
            for c in range(lo, hi + 1):
                if dim.hidden:
                    sh.hidden_cols.add(c)
                if dim.width:
                    sh.col_widths[c] = dim.width
        sh.objects = objects.get(ws.title, [])
        sheets.append(sh)
    return Book(str(p), "xlsx", sheets)


_NS = {
    "main": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "rel": "http://schemas.openxmlformats.org/package/2006/relationships",
    "xdr": "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
}
_KINDS = {"sp": "図形", "pic": "画像", "graphicFrame": "グラフ等", "cxnSp": "コネクタ", "grpSp": "グループ図形"}


def _rels(z: zipfile.ZipFile, part: str) -> dict[str, tuple[str, str]]:
    d, b = posixpath.split(part)
    rp = posixpath.join(d, "_rels", b + ".rels")
    if rp not in z.namelist():
        return {}
    root = ET.fromstring(z.read(rp))
    out = {}
    for rel in root.findall("rel:Relationship", _NS):
        tgt = rel.get("Target")
        tgt = tgt.lstrip("/") if tgt.startswith("/") else posixpath.normpath(posixpath.join(d, tgt))
        out[rel.get("Id")] = (rel.get("Type", ""), tgt)
    return out


def _drawing_objects(p: Path) -> dict[str, list[DrawingObject]]:
    """Parse DrawingML parts directly (openpyxl drops shapes/text boxes on load)."""
    out: dict[str, list[DrawingObject]] = {}
    try:
        with zipfile.ZipFile(p) as z:
            wb = ET.fromstring(z.read("xl/workbook.xml"))
            wrels = _rels(z, "xl/workbook.xml")
            for s in wb.findall("main:sheets/main:sheet", _NS):
                rid = s.get(f"{{{_NS['r']}}}id")
                if rid not in wrels:
                    continue
                sheet_part = wrels[rid][1]
                for typ, tgt in _rels(z, sheet_part).values():
                    if not typ.endswith("/drawing") or tgt not in z.namelist():
                        continue
                    root = ET.fromstring(z.read(tgt))
                    for anchor in list(root):
                        frm = anchor.find("xdr:from", _NS)
                        row = col = None
                        if frm is not None:
                            row = int(frm.findtext("xdr:row", "0", _NS)) + 1
                            col = int(frm.findtext("xdr:col", "0", _NS)) + 1
                        for child in anchor:
                            tag = child.tag.split("}")[-1]
                            if tag in _KINDS:
                                text = "".join(t.text or "" for t in child.iter(f"{{{_NS['a']}}}t"))
                                out.setdefault(s.get("name"), []).append(DrawingObject(_KINDS[tag], text, row, col))
    except (KeyError, zipfile.BadZipFile, ET.ParseError):
        pass
    return out


def _decode(data: bytes) -> str:
    for enc in ("utf-8-sig", "cp932"):
        try:
            return data.decode(enc)
        except UnicodeDecodeError:
            continue
    return data.decode("utf-8", errors="replace")


_PLAIN_NUM = re.compile(r"-?\d+(?:\.\d+)?")


def _csv_scalar(v: str):
    """CSV has no types: a plain ASCII number is a number; everything else stays text."""
    if _PLAIN_NUM.fullmatch(v) and not (len(v) > 1 and v.startswith("0") and "." not in v):
        return float(v) if "." in v else int(v)
    return v


def _read_csv(p: Path, delim: str) -> Book:
    text = _decode(p.read_bytes())
    sh = Sheet(p.stem)
    reader = csv.reader(io.StringIO(text, newline=""), delimiter=delim)
    widths = []
    r = 0
    for rec in reader:
        r += 1
        widths.append(len(rec))
        for c, v in enumerate(rec, start=1):
            if any(ch in v for ch in "\r\n"):
                sh.csv_multiline.append(r)
            if v != "":
                sh.values[(r, c)] = _csv_scalar(v)
    if widths:
        head = widths[0]
        sh.csv_bad_width = [i + 1 for i, w in enumerate(widths) if w != head and w != 0]
    sh.csv_multiline = sorted(set(sh.csv_multiline))
    return Book(str(p), "csv", [sh])

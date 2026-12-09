"""Synthetic "神エクセル" generators used by the tests and `kami demo`.

All data here is invented.  openpyxl cannot write cached formula results or
text boxes, so `patch_xlsx` adds them directly to the OOXML parts.
"""
from __future__ import annotations

import re
import shutil
import tempfile
import zipfile
from datetime import datetime
from pathlib import Path
from xml.sax.saxutils import escape

from openpyxl import Workbook
from openpyxl.worksheet.properties import PageSetupProperties
from openpyxl.styles import Alignment, Font, PatternFill

YELLOW = PatternFill("solid", fgColor="FFFF00")


def patch_xlsx(path, cached: dict[tuple[int, str], object] | None = None,
               textboxes: list[tuple[int, int, int, str]] | None = None) -> None:
    """cached: {(sheet_index, "D8"): value}; textboxes: [(sheet_index, row, col, text)] (1-based row/col)."""
    cached = cached or {}
    textboxes = textboxes or []
    src = Path(path)
    tmp = Path(tempfile.mkdtemp()) / src.name
    with zipfile.ZipFile(src) as zin, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
        files = {n: zin.read(n) for n in zin.namelist()}
        for (si, ref), val in cached.items():
            part = f"xl/worksheets/sheet{si + 1}.xml"
            xml = files[part].decode()
            pat = re.compile(rf'(<c r="{ref}"[^>]*>)(<f>.*?</f>)(<v\s*/>|<v>.*?</v>)?(</c>)')
            v = f"<v>{val}</v>"
            xml, n = pat.subn(lambda m: m.group(1) + m.group(2) + v + m.group(4), xml)
            assert n == 1, (ref, part)
            files[part] = xml.encode()
        by_sheet: dict[int, list] = {}
        for si, r, c, text in textboxes:
            by_sheet.setdefault(si, []).append((r, c, text))
        for k, (si, boxes) in enumerate(sorted(by_sheet.items()), start=1):
            anchors = []
            for n, (r, c, text) in enumerate(boxes, start=1):
                anchors.append(
                    f'<xdr:twoCellAnchor><xdr:from><xdr:col>{c - 1}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>{r - 1}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>'
                    f'<xdr:to><xdr:col>{c + 2}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>{r + 1}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>'
                    f'<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="{n + 1}" name="TextBox {n}"/><xdr:cNvSpPr txBox="1"/></xdr:nvSpPr>'
                    f'<xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1800000" cy="400000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr>'
                    f'<xdr:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>{escape(text)}</a:t></a:r></a:p></xdr:txBody></xdr:sp><xdr:clientData/></xdr:twoCellAnchor>')
            files[f"xl/drawings/drawing{k}.xml"] = (
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" '
                'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">' + "".join(anchors) + "</xdr:wsDr>").encode()
            ct = files["[Content_Types].xml"].decode()
            ct = ct.replace("</Types>", f'<Override PartName="/xl/drawings/drawing{k}.xml" '
                            'ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/></Types>')
            files["[Content_Types].xml"] = ct.encode()
            rels_part = f"xl/worksheets/_rels/sheet{si + 1}.xml.rels"
            rel = (f'<Relationship Id="rIdKamiDr{k}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" '
                   f'Target="../drawings/drawing{k}.xml"/>')
            if rels_part in files:
                files[rels_part] = files[rels_part].decode().replace("</Relationships>", rel + "</Relationships>").encode()
            else:
                files[rels_part] = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                                    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                                    + rel + "</Relationships>").encode()
            part = f"xl/worksheets/sheet{si + 1}.xml"
            xml = files[part].decode()
            tag = f'<drawing xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rIdKamiDr{k}"/>'
            xml = xml.replace("</worksheet>", tag + "</worksheet>")
            files[part] = xml.encode()
        for n, data in files.items():
            zout.writestr(n, data)
    shutil.move(str(tmp), src)


def make_demo(path) -> Path:
    """A realistic messy statistics sheet (all numbers invented)."""
    p = Path(path)
    wb = Workbook()
    ws = wb.active
    ws.title = "ごみ処理状況"
    ws["A1"] = "令和５年度　都道府県別　ごみ処理状況調査（速報）"
    ws.merge_cells("A1:H1")
    ws["A1"].alignment = Alignment(horizontal="center")
    ws["H3"] = "（単位：トン）"
    ws["A4"] = "都道府県"
    ws.merge_cells("A4:A5")
    ws["B4"] = "市　区　町　村"
    ws.merge_cells("B4:B5")
    ws["C4"] = "ごみ総排出量"
    ws.merge_cells("C4:D4")
    ws["C5"], ws["D5"] = "令和３年度", "令和４年度"
    ws["E4"] = "リサイクル率\n（％）"
    ws.merge_cells("E4:F4")
    ws["E5"], ws["F5"] = "令和３年度", "令和４年度"
    ws["G4"] = "収集方式"
    ws.merge_cells("G4:G5")
    ws["H4"] = "調査日"
    ws.merge_cells("H4:H5")
    ws["I4"] = "取組状況"
    ws.merge_cells("I4:I5")
    ws["J4"] = "委託先"
    ws.merge_cells("J4:J5")
    rows = [
        # A, B, C, D, E, F, G, H, I, J
        ("東京", "千 代 田 区", "１２,３４５", 12000, "21.5%", 22.1, "直営", "R5.10.1", "取組済", "(株)クリーン東京"),
        (None, "中央区", 8765, "8,900※1", 18.2, "X", "委託", "令和5年10月1日", "取り組み済み", "株式会社クリーン東京"),
        (None, "港区", 23456, "=C8+100", 19.9, 20.3, "直営", datetime(2023, 10, 1), "取組済", "㈱クリーン東京"),
        None,
        ("大阪", "大 阪 市", "45,678", "46,000", "１５．２％", 15.8, "その他（一部事務組合）", "R5.10.2", "検討中", "大阪環境整備(株)"),
        (None, "堺市", 30120, 29870, 17.0, 17.4, "委託", "R5.10.2", "取組み済", "大阪環境整備株式会社"),
        (None, "豊中市", "▲120", 0, None, 12.9, "〃", "R5.10.3", "検討中", "大阪環境整備(株)"),
        (None, "旧美原町", 0, 0, 0, "-", "直営", "R5.10.3", "検討中", None),
    ]
    r = 6
    for row in rows:
        if row is not None:
            for c, v in enumerate(row, start=1):
                if v is not None:
                    ws.cell(r, c, v)
        r += 1
    ws.merge_cells("A6:A8")
    ws.merge_cells("A10:A12")
    ws["D7"].fill = YELLOW
    ws["K7"] = "←要確認"
    ws.row_dimensions[13].hidden = True
    ws["A15"] = "注① 黄色のセルは速報値。"
    ws["A16"] = "注② 「X」は秘匿、「-」は該当なし。"
    ws["A17"] = "資料：○○県環境部（架空データ）"
    ws["A19"] = "参考：処理施設数"
    ws["A20"], ws["B20"] = "都道府県", "施設数"
    ws["A21"], ws["B21"] = "東京", 12
    ws["A22"], ws["B22"] = "大阪", 9
    ws["A23"], ws["B23"] = "愛知", 7
    ws["A24"], ws["B24"] = "合計", "=SUM(B21:B22)"  # range omission: the formula leaves out 愛知 (cached value 21, true sum 28)
    for col, w in zip("ABCDEFGHIJ", (10, 12, 12, 12, 10, 10, 18, 14, 12, 22)):
        ws.column_dimensions[col].width = w
    ws["E4"].alignment = Alignment(wrap_text=True)
    ws.page_setup.orientation = "landscape"  # print layout, as in the real thing
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    wb.save(p)
    patch_xlsx(p, cached={(0, "D8"): 23556, (0, "B24"): 21}, textboxes=[(0, 3, 12, "※この表は速報値を含みます")])
    return p


# ---------------------------------------------------------------- small fixtures
def wb_with(rows: list[list], title="Sheet1"):
    wb = Workbook()
    ws = wb.active
    ws.title = title
    for r, row in enumerate(rows, start=1):
        for c, v in enumerate(row, start=1):
            if v is not None:
                ws.cell(r, c, v)
    return wb, ws


def clean_table_rows():
    return [["地域", "人口(人)", "世帯数(世帯)"], ["北海道", 5100000, 2400000], ["青森県", 1200000, 510000]]

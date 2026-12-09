"""Grok Bot 試運転用の入力ファイル（すべて架空のデータ）を作る。
    python docs/grok-trial/make_inputs.py docs/grok-trial/inputs
"""
from __future__ import annotations

import shutil
import sys
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

OUT = Path(sys.argv[1] if len(sys.argv) > 1 else "docs/grok-trial/inputs")
OUT.mkdir(parents=True, exist_ok=True)
CITIES = ["架空市", "仮野町", "見本村", "例示市", "試験町", "サンプル市"]


def hidden_wide():
    wb = Workbook(); ws = wb.active; ws.title = "人口"
    ws["A1"] = "令和5年度 地区別の人口（架空の数字です）"
    ws.append([]); ws.append(["地区", "令和3年度", "令和4年度", "令和5年度", "メモ"])
    for i, c in enumerate(CITIES):
        ws.append([c, 12000 + 311 * i, 12100 + 305 * i, 12090 + 300 * i, "旧集計" if i == 2 else None])
    ws["A11"] = "※ 各年度10月1日現在"
    ws.row_dimensions[6].hidden = True      # 「見本村」の行（旧集計）
    ws.column_dimensions["E"].hidden = True  # メモ列
    wb.save(OUT / "02_hidden_wide.xlsx")


def survey():
    wb = Workbook(); ws = wb.active; ws.title = "回答"
    ws.append(["自治体名", "対応状況", "継続意向"])
    pat = ["取組済", "取り組み済み", "取組み済", "検討中", "未着手", "取組済", "取り組み済み", "ｹﾝﾄｳ中" if False else "検討中"]
    names = [f"{c}{n}" for c in ("架空", "仮野", "見本") for n in ("A", "B", "C", "D", "E", "F", "G", "H")]
    cont = ["はい", "ハイ", "いいえ", "はい"]
    for i, n in enumerate(names):
        ws.append([n, pat[i % len(pat)], cont[i % len(cont)]])
    ws.append(["例示ＺＺ", "取組済", "はい"])   # 全角英数
    wb.save(OUT / "03_survey.xlsx")


def totals():
    wb = Workbook(); ws = wb.active; ws.title = "部署別"
    ws.append(["部署", "4月", "5月", "6月"])
    rows = [("総務課", 10, 12, 11), ("企画課", 20, 22, 21), ("税務課", 30, 31, 29), ("福祉課", 40, 41, 43)]
    for r in rows:
        ws.append(list(r))
    ws.append(["合計", "=SUM(B2:B5)", "=SUM(C2:C5)", "=SUM(D2:D4)"])   # 6月だけ範囲漏れ（福祉課が足されていない）
    wb.save(OUT / "04_totals.xlsx")
    from kami_excel.samples import patch_xlsx   # openpyxl は計算結果を保存できないので、Excel が保存したのと同じ形に直す
    patch_xlsx(OUT / "04_totals.xlsx", cached={(0, "B6"): 100, (0, "C6"): 106, (0, "D6"): 61})


def yearly():
    for y, hdr in ((2021, ["施設名", "件数", "金額(千円)"]), (2022, ["施設名", "件数", "金額(千円)"]), (2023, ["施設名", "件数(件)", "金額（千円）"])):
        wb = Workbook(); ws = wb.active; ws.title = f"{y}年度"
        ws.append(hdr)
        for i, n in enumerate(["第一センター", "第二センター", "第三センター"]):
            ws.append([n, 100 + 7 * i + (y - 2021) * 5, 5000 + 120 * i + (y - 2021) * 80])
        wb.save(OUT / f"05_year_{y}.xlsx")


def old_xls():
    import xlwt
    wb = xlwt.Workbook(); ws = wb.add_sheet("月報")
    ws.write_merge(0, 0, 0, 3, "令和5年 月別の相談件数（架空）")
    for j, h in enumerate(["月", "電話", "窓口", "合計"]):
        ws.write(2, j, h)
    for i, m in enumerate(["4月", "5月", "6月"]):
        ws.write(3 + i, 0, m); ws.write(3 + i, 1, 40 + i); ws.write(3 + i, 2, 12 + i); ws.write(3 + i, 3, 52 + 2 * i)
    wb.save(str(OUT / "06_old.xls"))


def form():
    wb = Workbook(); ws = wb.active; ws.title = "申請書"
    for c in range(1, 41):
        ws.column_dimensions[get_column_letter(c)].width = 2.2
    ws.merge_cells("A1:AN2"); ws["A1"] = "施設利用申請書（架空）"
    ws.merge_cells("A4:F5"); ws["A4"] = "申請者名"; ws.merge_cells("G4:V5"); ws["G4"] = "架空 太郎"
    ws.merge_cells("A7:F8"); ws["A7"] = "利用日"; ws.merge_cells("G7:V8"); ws["G7"] = "令和5年10月1日"
    ws.merge_cells("A10:F11"); ws["A10"] = "人数"; ws.merge_cells("G10:L11"); ws["G10"] = 12
    ws.merge_cells("A13:F14"); ws["A13"] = "備考"; ws.merge_cells("G13:AN16"); ws["G13"] = "駐車場を2台分使用"
    wb.save(OUT / "07_form_hogan.xlsx")


def fake_xlsb():
    (OUT / "08_binary.xlsb").write_bytes(b"PK\x03\x04" + bytes(range(64)))   # 中身は読めない（形式の確認用）


if __name__ == "__main__":
    for f in (hidden_wide, survey, totals, yearly, old_xls, form, fake_xlsb):
        f()
    shutil.copy(Path(__file__).resolve().parents[2] / "demo" / "kami_demo.xlsx", OUT / "01_kami_demo.xlsx")
    print("wrote", sorted(p.name for p in OUT.iterdir()))

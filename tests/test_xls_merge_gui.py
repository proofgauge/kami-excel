"""Legacy .xls (xlrd), merging same-format files, formatting, and the local GUI."""
import json
import threading
import urllib.request
import zipfile
from pathlib import Path

import pytest
from openpyxl import Workbook, load_workbook

from kami_excel import diagnose, fix, merge_files, score
from kami_excel.workbook import read_book

xlwt = pytest.importorskip("xlwt")


def make_xls(path: Path, rows, merge=None, bold_header=True, fmt_cells=None):
    wb = xlwt.Workbook()
    ws = wb.add_sheet("S")
    bold = xlwt.easyxf("font: bold on")
    for r, row in enumerate(rows):
        for c, v in enumerate(row):
            style = bold if (r == 0 and bold_header) else (fmt_cells or {}).get((r, c), xlwt.Style.default_style)
            if v is not None and not (merge and (r, c) in merge):
                ws.write(r, c, v, style)
    if merge:
        for r0, r1, c0, c1, v in merge:
            ws.write_merge(r0, r1, c0, c1, v)
    wb.save(str(path))
    return path


# ---------------------------------------------------------------- .xls
def test_xls_is_read_and_scored_as_legacy_format(tmp_path):
    p = make_xls(tmp_path / "t.xls", [["地域", "人口(人)"], ["東京", 100], ["大阪", 200], ["京都", 300]])
    b = read_book(p)
    assert b.fmt == "xls" and b.sheets[0].values[(2, 1)] == "東京" and b.sheets[0].values[(2, 2)] == 100
    d = diagnose(p)
    l101 = [i for i in d.issues if i.rule == "L1-01"]
    assert l101 and l101[0].autofix and "xlsx" in l101[0].message
    assert score(d).levels[1].score == 0  # FATAL: the rule text names Excel(.xlsx)
    r = fix(p, tmp_path / "o")
    assert r.xlsx.suffix == ".xlsx" and "L1-01" in {c.rule for c in r.changes}
    assert score(diagnose(r.xlsx)).levels[1].score == 100


def test_xls_merged_cells_and_formulas_note(tmp_path):
    p = tmp_path / "m.xls"
    wb = xlwt.Workbook()
    ws = wb.add_sheet("S")
    for j, h in enumerate(["都道府県", "市区町村", "人口(人)"]):
        ws.write(0, j, h)
    ws.write_merge(1, 2, 0, 0, "東京都")
    ws.write(1, 1, "千代田区"); ws.write(1, 2, 10)
    ws.write(2, 1, "中央区"); ws.write(2, 2, 20)
    ws.write(3, 0, "大阪府"); ws.write(3, 1, "北区"); ws.write(3, 2, 30)
    wb.save(str(p))
    d = diagnose(p)
    assert any(i.rule == "L1-12" for i in d.issues)
    assert "L2-06" not in d.evaluated  # xlrd cannot see formulas: not claimed as checked
    out = [list(x) for x in load_workbook(fix(p, tmp_path / "o").xlsx).worksheets[0].iter_rows(values_only=True)]
    assert out[2][:2] == ["東京都", "中央区"]


def test_broken_xls_gives_clear_error(tmp_path):
    p = tmp_path / "bad.xls"
    p.write_bytes(b"this is not an xls")
    d = diagnose(p)
    assert d.issues and d.issues[0].rule == "L1-01"


def test_xlrd_license_is_bsd():
    import importlib.metadata as m
    assert "BSD" in (m.metadata("xlrd")["License"] or "")


# ---------------------------------------------------------------- merge
def _book(path, rows):
    wb = Workbook()
    ws = wb.active
    for r in rows:
        ws.append(r)
    wb.save(path)
    return path


def test_merge_same_format_files_with_source_columns(tmp_path):
    a = _book(tmp_path / "2021.xlsx", [["地域", "回答", "件数(件)"], ["東京", "取組済", 10], ["大阪", "検討中", 5], ["京都", "取組済", 3]])
    b = _book(tmp_path / "2022.xlsx", [["地域", "回答", "件数(件)"], ["北海道", "取組済", 7], ["沖縄", "検討中", 2], ["福岡", "取組済", 1]])
    r = merge_files([a, b], tmp_path / "o")
    assert r.groups == 1 and r.unmerged == 0
    ws = load_workbook(r.xlsx)["結合"]
    rows = [[c.value for c in row] for row in ws.iter_rows()]
    assert rows[0][:2] == ["出典ファイル", "出典シート"] and len(rows) == 7
    assert {x[0] for x in rows[1:]} == {"2021.xlsx", "2022.xlsx"}
    assert score(diagnose(r.xlsx)).levels[1].score == 100


def test_merge_wide_years_become_stackable(tmp_path):
    a = _book(tmp_path / "a.xlsx", [["地域", "2021年(人)"], ["北海道", 1], ["青森県", 2]])
    b = _book(tmp_path / "b.xlsx", [["地域", "2022年(人)"], ["北海道", 3], ["青森県", 4]])
    # a single year column is not "wide"; both files keep their own column name -> kept apart, flagged
    r = merge_files([a, b], tmp_path / "o")
    assert r.groups == 0 and r.unmerged == 2 and any(w.rule == "MERGE" for w in r.warnings)
    a = _book(tmp_path / "a2.xlsx", [["地域", "2020年(人)", "2021年(人)"], ["北海道", 1, 2], ["青森県", 3, 4]])
    b = _book(tmp_path / "b2.xlsx", [["地域", "2022年(人)", "2023年(人)"], ["北海道", 5, 6], ["青森県", 7, 8]])
    r = merge_files([a, b], tmp_path / "o2")
    assert r.groups == 1
    ws = load_workbook(r.xlsx)["結合"]
    rows = [list(row) for row in ws.iter_rows(values_only=True)]
    assert len(rows) == 9 and "時点" in rows[0]


def test_merge_unlike_tables_are_kept_apart_and_flagged(tmp_path):
    a = _book(tmp_path / "a.xlsx", [["支店", "人口(人)"], ["甲", 1], ["乙", 2]])
    b = _book(tmp_path / "b.xlsx", [["名前", "点数(点)"], ["x", 1], ["y", 2]])
    r = merge_files([a, b], tmp_path / "o")
    assert r.groups == 0 and r.unmerged == 2
    assert len(load_workbook(r.xlsx).sheetnames) == 2


def test_merge_column_order_may_differ_and_mixed_xls(tmp_path):
    a = _book(tmp_path / "a.xlsx", [["支店", "人口(人)", "世帯数(世帯)"], ["甲", 1, 2], ["乙", 3, 4]])
    b = make_xls(tmp_path / "b.xls", [["世帯数(世帯)", "支店", "人口(人)"], [20, "丙", 10], [40, "丁", 30]])
    r = merge_files([a, b], tmp_path / "o")
    rows = [list(row) for row in load_workbook(r.xlsx)["結合"].iter_rows(values_only=True)]
    assert rows[0][2:] == ["支店", "人口(人)", "世帯数(世帯)"]
    assert [x[2:] for x in rows[3:]] == [["丙", 10, 20], ["丁", 30, 40]]


def test_merge_directory_and_errors(tmp_path):
    _book(tmp_path / "in" / "a.xlsx", [["a", "b"], [1, 2]]) if (tmp_path / "in").mkdir() is None else None
    with pytest.raises(ValueError):
        merge_files([tmp_path / "in"], tmp_path / "o")  # only one file in the folder


def test_merge_unifies_variants_across_files(tmp_path):
    a = _book(tmp_path / "a.xlsx", [["部署", "回答", "件数(件)"], ["A", "株式会社X", 1], ["B", "株式会社X", 2], ["C", "他社", 3]])
    b = _book(tmp_path / "b.xlsx", [["部署", "回答", "件数(件)"], ["D", "(株)X", 4], ["E", "他社", 5], ["F", "他社", 6]])
    r = merge_files([a, b], tmp_path / "o")
    vals = [row[3] for row in load_workbook(r.xlsx)["結合"].iter_rows(min_row=2, values_only=True)]
    assert "(株)X" not in vals and vals.count("株式会社X") == 3


# ---------------------------------------------------------------- formatting
def test_basic_formatting_is_preserved_or_added(tmp_path):
    p = tmp_path / "f.xlsx"
    wb = Workbook()
    ws = wb.active
    ws.append(["支店", "金額(円)", "率(%)"])
    ws.append(["甲", 1234567, 0.256])
    ws.append(["乙", 7654321, 0.3])
    for row in ws.iter_rows(min_row=2, min_col=2, max_col=2):
        row[0].number_format = "#,##0"
    for row in ws.iter_rows(min_row=2, min_col=3, max_col=3):
        row[0].number_format = "0.0%"
    wb.save(p)
    out = load_workbook(fix(p, tmp_path / "o").xlsx).worksheets[0]
    assert out["B2"].number_format == "#,##0" and out["C2"].number_format == "0.0%"
    assert out["A1"].font.b and out.freeze_panes == "A2" and out.auto_filter.ref


def test_formatted_output_has_no_l1_11_issue(tmp_path):
    p = _book(tmp_path / "f.xlsx", [["地域", "人口(人)"], ["東京", 1], ["大阪", 2]])
    r = fix(p, tmp_path / "o")
    assert not [i for i in diagnose(r.xlsx).issues if i.rule == "L1-11"]


# ---------------------------------------------------------------- GUI
def _post(url, token, data=b"", headers=None):
    req = urllib.request.Request(url, data=data, method="POST", headers={"X-Kami-Token": token, **(headers or {})})
    try:
        with urllib.request.urlopen(req, timeout=20) as r:
            return r.status, json.loads(r.read())
    except urllib.error.HTTPError as e:
        return e.code, json.loads(e.read() or b"{}")


@pytest.fixture
def gui(tmp_path):
    from kami_excel.gui import make_server
    srv, token = make_server(port=0, workdir=tmp_path / "gui")
    t = threading.Thread(target=srv.serve_forever, daemon=True)
    t.start()
    yield f"http://127.0.0.1:{srv.server_address[1]}", token
    srv.shutdown()
    srv.server_close()


def test_gui_page_is_served_only_on_loopback_with_token(gui):
    base, token = gui
    html = urllib.request.urlopen(base + "/").read().decode()
    assert "ドラッグ" in html and token in html
    code, _ = _post(base + "/api/session", "wrong")
    assert code == 403
    req = urllib.request.Request(base + "/", headers={"Host": "evil.example.com"})
    with pytest.raises(urllib.error.HTTPError) as e:
        urllib.request.urlopen(req)
    assert e.value.code == 403


def test_gui_upload_run_and_download(gui, tmp_path):
    base, token = gui
    p = _book(tmp_path / "神.xlsx", [["地域", "人口(人)"], ["東京", "１,２３４"], ["大阪", "2,345"], ["京都", "3,456"]])
    code, j = _post(base + "/api/session", token)
    sid = j["session"]
    code, _ = _post(f"{base}/api/upload?session={sid}&name=%E7%A5%9E.xlsx", token, p.read_bytes())
    assert code == 200
    code, res = _post(f"{base}/api/run?session={sid}", token, json.dumps({}).encode(), {"Content-Type": "application/json"})
    assert code == 200
    item = res["results"][0]
    assert item["title"] == "神.xlsx" and item["levels"][1]["before"] < item["levels"][1]["after"]
    assert "神_tidy.xlsx" in res["files"]
    data = urllib.request.urlopen(f"{base}/dl/{sid}/all.zip?t={token}").read()
    z = tmp_path / "a.zip"
    z.write_bytes(data)
    assert "神_tidy.xlsx" in zipfile.ZipFile(z).namelist()


def test_gui_rejects_bad_names_and_traversal(gui):
    base, token = gui
    _, j = _post(base + "/api/session", token)
    sid = j["session"]
    code, _ = _post(f"{base}/api/upload?session={sid}&name=evil.exe", token, b"x")
    assert code == 400
    code, _ = _post(f"{base}/api/upload?session={sid}&name=..%2F..%2Fx.xlsx", token, b"PK")
    assert code == 200  # stored under its base name only
    assert not (Path(__file__).parent / "x.xlsx").exists()
    with pytest.raises(urllib.error.HTTPError) as e:
        urllib.request.urlopen(f"{base}/dl/{sid}/..%2F..%2Fetc%2Fpasswd?t={token}")
    assert e.value.code == 404


def test_gui_merge_two_files(gui, tmp_path):
    base, token = gui
    a = _book(tmp_path / "a.xlsx", [["地域", "人口(人)"], ["東京", 1], ["大阪", 2]])
    b = _book(tmp_path / "b.xlsx", [["地域", "人口(人)"], ["京都", 3], ["奈良", 4]])
    _, j = _post(base + "/api/session", token)
    sid = j["session"]
    for p in (a, b):
        _post(f"{base}/api/upload?session={sid}&name={p.name}", token, p.read_bytes())
    code, res = _post(f"{base}/api/run?session={sid}", token, json.dumps({"merge": True}).encode())
    assert code == 200 and "merged_tidy.xlsx" in res["files"] and "結合" in res["results"][0]["title"]


def test_duplicate_upload_does_not_replace_first_file(gui):
    base, token = gui
    _, j = _post(base + "/api/session", token)
    sid = j["session"]
    url = f"{base}/api/upload?session={sid}&name=report.csv"
    assert _post(url, token, b"label,amount\nEast,55\nWest,12\n")[0] == 200
    code, data = _post(url, token, b"label,amount\nNorth,42\nEast,11\n")
    assert code == 409 and "重複" in data["error"]
    assert _post(f"{base}/api/run?session={sid}", token)[0] == 200
    csv = urllib.request.urlopen(f"{base}/dl/{sid}/report_report.csv?t={token}").read()
    assert b"East,55" in csv and b"North,42" not in csv

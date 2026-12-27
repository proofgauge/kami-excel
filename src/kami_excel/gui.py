"""A small local web page for people who do not use a terminal.

``kami gui`` starts a server on 127.0.0.1 only (nothing leaves the PC), opens the browser, and shows a
drag-and-drop page.  Standard library only (``http.server``); no JavaScript framework, no network access.
Files are copied to a temporary folder, processed by the same code as the CLI, and offered as downloads.
Original implementation.
"""
from __future__ import annotations

import json
import re
import secrets
import shutil
import tempfile
import threading
import webbrowser
import zipfile
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import parse_qs, quote, unquote, urlparse

from .checks import diagnose
from .fixer import fix
from .merge import merge_files
from .report import explain_text
from .rules import RULES
from .scoring import score

MAX_UPLOAD = 200 * 1024 * 1024
ALLOWED = {".xlsx", ".xlsm", ".xls", ".csv", ".tsv"}

PAGE = """<!doctype html>
<html lang="ja"><head><meta charset="utf-8"><title>kami — 神エクセルを機械が読める表に</title>
<meta name="viewport" content="width=device-width,initial-scale=1">
<style>
body{font-family:"Yu Gothic UI","Hiragino Sans",Meiryo,sans-serif;max-width:860px;margin:2rem auto;padding:0 1rem;color:#222;line-height:1.6}
h1{font-size:1.5rem}.sub{color:#555}
#drop{border:3px dashed #7a9cc6;border-radius:12px;padding:2.5rem 1rem;text-align:center;background:#f5f9ff;cursor:pointer}
#drop.over{background:#e1edff}#files{margin:.8rem 0;color:#333}
fieldset{border:1px solid #ccd;border-radius:8px;margin:1rem 0;padding:.6rem 1rem}label{display:block;margin:.3rem 0}
button{font-size:1.1rem;padding:.7rem 1.6rem;border:0;border-radius:8px;background:#2a6fdb;color:#fff;cursor:pointer}
button:disabled{background:#9ab}table{border-collapse:collapse;margin:.5rem 0}td,th{border:1px solid #ccd;padding:.3rem .8rem;text-align:right}th:first-child,td:first-child{text-align:left}
pre{white-space:pre-wrap;background:#f6f6f6;padding:.8rem;border-radius:8px}.ok{color:#0a7d33}.dl a{display:inline-block;margin:.2rem .6rem .2rem 0}
small{color:#666}
</style></head><body>
<h1>kami — 神エクセルを機械が読める表に</h1>
<p class="sub">Excel(.xlsx / .xls)や CSV をここに入れると、問題の診断・整形・修正前後の点数をまとめて出します。
ファイルはこのパソコンの外には送られません。元のファイルは変更しません。</p>
<div id="drop" tabindex="0" role="button">ここにファイルをドラッグ&ドロップ<br><small>(クリックして選ぶこともできます。複数OK)</small>
<input id="pick" type="file" multiple accept=".xlsx,.xlsm,.xls,.csv,.tsv" hidden></div>
<div id="files"></div>
<fieldset><legend>オプション</legend>
<label><input type="checkbox" id="merge"> 複数のファイルを1つの表に結合する(同じ形式のファイル用。出典ファイル列を付けます)</label>
<label><input type="checkbox" id="wide"> 年度などの列を横に並べたまま残す（縦持ちに変換しない）</label>
<label><input type="checkbox" id="totals"> 合計行・小計行(内訳の和と一致したもの)を別シートに分ける</label>
<label><input type="checkbox" id="vall"> 表記ゆれの「提案」も自動で適用する(「取組済」と「取り組み済み」など。安全なものは常に自動で直します)</label>
<label><input type="checkbox" id="hidden"> 非表示の行・列を削除する</label>
</fieldset>
<button id="go" disabled>整形する</button> <span id="status" role="status"></span>
<div id="result" aria-live="polite"></div>
<script>
const TOKEN="__TOKEN__";let files=[],busy=false;
const drop=document.getElementById('drop'),pick=document.getElementById('pick');
function show(){
 document.getElementById('result').replaceChildren();
 document.getElementById('files').textContent=files.map(f=>f.name).join(' / ');
 document.getElementById('go').disabled=!files.length;
 const merge=document.getElementById('merge');
 merge.disabled=files.length < 2;
 if(merge.disabled) merge.checked=false;
}
drop.onclick=()=>{if(!busy)pick.click()};pick.onchange=()=>{files=[...pick.files];show()};
drop.onkeydown=e=>{if(e.key==='Enter'||e.key===' '){e.preventDefault();drop.click()}};
drop.ondragover=e=>{e.preventDefault();drop.classList.add('over')};drop.ondragleave=()=>drop.classList.remove('over');
drop.ondrop=e=>{e.preventDefault();drop.classList.remove('over');if(!busy){files=[...e.dataTransfer.files];show()}};
const esc=s=>String(s).replace(/[&<>]/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;'}[c]));
function render(j,sid){
  let h='';
  for(const it of j.results){
   h+='<h2>'+esc(it.title)+'</h2>';
   if(it.before){h+='<table><tr><th></th><th>修正前</th><th>修正後</th></tr>'+it.levels.map(l=>'<tr><td>'+esc(l.name)+'</td><td>'+l.before+'</td><td class="ok">'+l.after+'</td></tr>').join('')+'</table>'}
   else{h+='<table><tr><th></th><th>修正後</th></tr>'+it.levels.map(l=>'<tr><td>'+esc(l.name)+'</td><td class="ok">'+l.after+'</td></tr>').join('')+'</table>'}
   h+='<p>'+esc(it.summary)+'</p>';
   if(it.warnings.length){h+='<p><b>人の確認が必要なもの</b></p><ul>'+it.warnings.map(w=>'<li>'+esc(w)+'</li>').join('')+'</ul>'}
   if(it.explain){h+='<details><summary>くわしい説明</summary><pre>'+esc(it.explain)+'</pre></details>'}
  }
  h+='<p class="dl"><b>ダウンロード:</b> <a href="/dl/'+sid+'/all.zip?t='+TOKEN+'">すべてまとめて(zip)</a>'+j.files.map(f=>'<a href="/dl/'+sid+'/'+encodeURIComponent(f)+'?t='+TOKEN+'">'+esc(f)+'</a>').join('')+'</p>';
  h+='<p><small>点数はデジタル庁が公開している配点式による参考値で、政府の公式な評価ではありません。</small></p>';
  document.getElementById('result').innerHTML=h;
}
document.getElementById('go').onclick=async()=>{
 const st=document.getElementById('status'),res=document.getElementById('result');res.innerHTML='';
 try{
  document.getElementById('go').disabled=true;
  busy=true;document.querySelector('fieldset').disabled=true;
  st.textContent='ファイルを読み込み中…';
  const sid=(await (await fetch('/api/session',{method:'POST',headers:{'X-Kami-Token':TOKEN}})).json()).session;
  for(const f of files){const r=await fetch('/api/upload?session='+sid+'&name='+encodeURIComponent(f.name),{method:'POST',headers:{'X-Kami-Token':TOKEN},body:f});
   if(!r.ok) throw new Error((await r.json()).error || f.name+' を読み込めません')}
  st.textContent='整形中…';
  const r=await fetch('/api/run?session='+sid,{method:'POST',headers:{'X-Kami-Token':TOKEN,'Content-Type':'application/json'},body:JSON.stringify({
   merge:document.getElementById('merge').checked,totals:document.getElementById('totals').checked?'separate':'flag',
   variants:document.getElementById('vall').checked?'all':'safe',drop_hidden:document.getElementById('hidden').checked,
   melt:!document.getElementById('wide').checked})});
  const j=await r.json(); if(!r.ok) throw new Error(j.error||'失敗しました');
  st.textContent='';render(j,sid);
 }catch(e){st.textContent='';res.innerHTML='<p style="color:#b00">'+esc(e.message)+'</p>'}
 finally{busy=false;document.querySelector('fieldset').disabled=false;document.getElementById('go').disabled=!files.length}
};
show();
</script></body></html>"""

LEVEL_NAME = {1: "レベル1 閲覧・転記可能", 2: "レベル2 集計・分析可能", 3: "レベル3 連携・自動化可能"}


def _fmt(v):
    return "—" if v is None else v


def _levels(before, after):
    return [{"name": LEVEL_NAME[lv], "before": _fmt(before.levels[lv].score) if before else None, "after": _fmt(after.levels[lv].score)}
            for lv in (1, 2, 3)]


def _warn_lines(ws, n=12):
    ws = sorted(ws, key=lambda w: w.rule not in {"MERGE", "L3-09"})
    lines = [f"[{RULES[w.rule].id if w.rule in RULES else w.rule}] {w.sheet} {w.cell}: {w.action}" for w in ws[:n]]
    if len(ws) > n:
        lines.append(f"…ほか{len(ws) - n}件(変更ログ CSV を見てください)")
    return lines


def run_job(folder: Path, merge: bool = False, totals: str = "flag", variants: str = "safe",
            drop_hidden: bool = False, melt: bool = True) -> dict:
    """Process every uploaded file in ``folder/in`` and write results to ``folder/out``."""
    src = sorted(p for p in (folder / "in").iterdir() if p.suffix.lower() in ALLOWED)
    if not src:
        raise ValueError("対応しているファイル(.xlsx / .xls / .csv)がありません")
    out = folder / "out"
    out.mkdir(exist_ok=True)
    results = []
    opts = dict(drop_hidden=drop_hidden, variants=variants, totals=totals, melt=melt)
    if merge and len(src) >= 2:
        r = merge_files(src, out, stem="merged", **opts)
        after = score(diagnose(r.xlsx))
        results.append({
            "title": f"{len(src)}ファイルの結合結果", "before": False, "levels": _levels(None, after),
            "summary": f"結合表 {r.groups}個、結合せず別シートに残した表 {r.unmerged}個。変更 {len(r.changes)} 件 / 要確認 {len(r.warnings)} 件。",
            "warnings": _warn_lines(r.warnings), "explain": ""})
    else:
        for i, p in enumerate(src, start=1):
            # Identical stems (e.g. report.csv and report.xlsx) are common.
            sub = out / f"{i:03d}_{p.name}" if len(src) > 1 else out
            r = fix(p, sub, **opts)
            d0, d1 = diagnose(p), diagnose(r.xlsx)
            b, a = score(d0), score(d1)
            results.append({
                "title": p.name, "before": True, "levels": _levels(b, a),
                "summary": f"自動で直したところ {len(r.changes)} 件 / 人の確認が必要 {len(r.warnings)} 件。",
                "warnings": _warn_lines(r.warnings), "explain": explain_text(d0, d1, r, b, a)})
    zpath = out / "all.zip"
    with zipfile.ZipFile(zpath, "w", zipfile.ZIP_DEFLATED) as z:
        for f in sorted(out.rglob("*")):
            if f.is_file() and f != zpath:
                z.write(f, f.relative_to(out).as_posix())
    files = sorted(f.relative_to(out).as_posix() for f in out.rglob("*") if f.is_file() and f != zpath and f.suffix in (".xlsx", ".csv"))
    return {"results": results, "files": files}


def _safe_name(name: str) -> str:
    # parse_qs already decoded the upload name.
    name = Path(name.replace("\\", "/")).name
    name = re.sub(r"[\x00-\x1f<>:\"|?*]", "_", name).strip(". ")
    return name or "upload"


class _Server(ThreadingHTTPServer):
    daemon_threads = True


def make_server(host: str = "127.0.0.1", port: int = 0, workdir: Path | None = None) -> tuple[_Server, str]:
    token = secrets.token_urlsafe(16)
    root = Path(workdir or tempfile.mkdtemp(prefix="kami-gui-"))
    root.mkdir(parents=True, exist_ok=True)

    class H(BaseHTTPRequestHandler):
        server_version = "kami"

        def log_message(self, *a):  # quiet
            pass

        # -- helpers
        def _host_ok(self) -> bool:
            host_hdr = (self.headers.get("Host") or "").rsplit(":", 1)[0].strip("[]")
            return host_hdr in ("127.0.0.1", "localhost", "::1")

        def _authed(self) -> bool:
            q = parse_qs(urlparse(self.path).query)
            return self._host_ok() and (self.headers.get("X-Kami-Token") == token or q.get("t", [""])[0] == token)

        def _send(self, code, body: bytes, ctype="application/json; charset=utf-8", extra=None):
            self.send_response(code)
            self.send_header("Content-Type", ctype)
            self.send_header("Content-Length", str(len(body)))
            self.send_header("Cache-Control", "no-store")
            for k, v in (extra or {}).items():
                self.send_header(k, v)
            self.end_headers()
            self.wfile.write(body)

        def _json(self, code, obj):
            self._send(code, json.dumps(obj, ensure_ascii=False).encode())

        def _session(self, create=False) -> Path | None:
            sid = parse_qs(urlparse(self.path).query).get("session", [""])[0]
            if not re.fullmatch(r"[A-Za-z0-9_-]{8,40}", sid or ""):
                return None
            p = root / sid
            return p if p.is_dir() else None

        # -- routes
        def do_GET(self):
            u = urlparse(self.path)
            if not self._host_ok():
                return self._send(403, b"forbidden", "text/plain")
            if u.path == "/":
                return self._send(200, PAGE.replace("__TOKEN__", token).encode(), "text/html; charset=utf-8")
            m = re.fullmatch(r"/dl/([A-Za-z0-9_-]{8,40})/(.+)", u.path)
            if m and self._authed():
                base = (root / m.group(1) / "out").resolve()
                f = (base / unquote(m.group(2))).resolve()
                if base in f.parents and f.is_file():
                    return self._send(200, f.read_bytes(), "application/octet-stream",
                                      {"Content-Disposition": "attachment; filename*=UTF-8''" + quote(f.name)})
            return self._send(404, b"not found", "text/plain")

        def do_POST(self):
            u = urlparse(self.path)
            if not self._authed():
                return self._json(403, {"error": "forbidden"})
            try:
                if u.path == "/api/session":
                    sid = secrets.token_urlsafe(12)
                    (root / sid / "in").mkdir(parents=True)
                    return self._json(200, {"session": sid})
                sess = self._session()
                if sess is None:
                    return self._json(400, {"error": "session が不正です"})
                n = int(self.headers.get("Content-Length") or 0)
                if u.path == "/api/upload":
                    if n > MAX_UPLOAD:
                        return self._json(413, {"error": "ファイルが大きすぎます(200MBまで)"})
                    name = _safe_name(parse_qs(u.query).get("name", ["upload"])[0])
                    if Path(name).suffix.lower() not in ALLOWED:
                        return self._json(400, {"error": f"{name}: 対応していない形式です(.xlsx .xls .csv)"})
                    try:
                        with (sess / "in" / name).open("xb") as f:
                            f.write(self.rfile.read(n))
                    except FileExistsError:
                        return self._json(409, {"error": f"「{name}」が重複しています。ファイル名を変えて選び直してください。"})
                    return self._json(200, {"ok": True})
                if u.path == "/api/run":
                    opts = json.loads(self.rfile.read(n) or b"{}")
                    res = run_job(sess, merge=bool(opts.get("merge")),
                                  totals=opts.get("totals") if opts.get("totals") in ("flag", "separate") else "flag",
                                  variants=opts.get("variants") if opts.get("variants") in ("safe", "all") else "safe",
                                  drop_hidden=bool(opts.get("drop_hidden")), melt=bool(opts.get("melt", True)))
                    return self._json(200, res)
            except (ValueError, OSError) as e:
                return self._json(400, {"error": str(e)})
            except Exception as e:  # keep the page usable; show the reason
                return self._json(500, {"error": f"処理に失敗しました: {type(e).__name__}: {e}"})
            return self._json(404, {"error": "not found"})

    srv = _Server((host, port), H)
    srv.kami_root = root  # type: ignore[attr-defined]
    return srv, token


def serve(port: int = 8765, open_browser: bool = True) -> None:
    try:
        srv, _ = make_server(port=port)
    except OSError:
        srv, _ = make_server(port=0)
    url = f"http://127.0.0.1:{srv.server_address[1]}/"
    print(f"kami: ブラウザで {url} を開いてください(終了は Ctrl+C か、この窓を閉じる)")
    if open_browser:
        threading.Timer(0.5, lambda: webbrowser.open(url)).start()
    try:
        srv.serve_forever()
    except KeyboardInterrupt:
        pass
    finally:
        srv.server_close()
        shutil.rmtree(srv.kami_root, ignore_errors=True)  # type: ignore[attr-defined]

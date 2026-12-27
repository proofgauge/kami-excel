"""`kami` command line."""
from __future__ import annotations

import argparse
import json
import sys
import tempfile
from pathlib import Path

from . import __version__
from .checks import diagnose
from .fixer import fix
from .report import diagnosis_text, explain_text, score_text
from .rules import GYOUSEI, HARUNOBU, RULES, SOUMU
from .scoring import score


def _out(s: str):
    sys.stdout.write(s + "\n")


def _diag_json(d):
    return {
        "file": d.path,
        "issues": [i.to_dict() for i in d.issues],
        "review_items": _review_items(d),
        "evaluated_rules": sorted(d.evaluated),
        "failed_rules": sorted(d.failed()),
        "score": score(d).as_dict(),
    }


def cmd_diagnose(a):
    d = diagnose(a.file)
    if a.json:
        _out(json.dumps(_diag_json(d), ensure_ascii=False, indent=2, default=str))
    else:
        _out(diagnosis_text(d, max_per_rule=a.max))
        _out("")
        _out(score_text(score(d)))
    return 1 if (a.strict and d.issues) else 0


def _review_items(result):
    """Summarize skipped transformations without echoing any data values."""
    return [{"rule": w.rule, "sheet": w.sheet, "location": w.cell, "reason": w.action}
            for w in result.warnings if w.rule in {"MERGE", "L1-07", "L2-01", "L2-02", "L2-03", "L2-06", "L3-09"}]


def _review_text(result):
    for item in _review_items(result):
        _out(f"要確認 [{item['rule']}] {item['sheet']} {item['location']}　{item['reason']}")


def cmd_fix(a):
    r = fix(a.file, a.out, drop_hidden=a.drop_hidden, melt=not a.no_melt, write_csv=not a.no_csv, notes=a.notes,
            variants=a.variants, totals=a.totals)
    before, after = score(diagnose(a.file)), score(diagnose(r.xlsx))
    if a.json:
        _out(json.dumps({"xlsx": str(r.xlsx), "csv": [str(p) for p in r.csvs], "changes_csv": str(r.changes_csv),
                         "changes": len(r.changes), "warnings": len(r.warnings),
                         "review_items": _review_items(r),
                         "score_before": before.as_dict(), "score_after": after.as_dict()}, ensure_ascii=False, indent=2))
        return 0
    _out(f"整形済み Excel : {r.xlsx}")
    for p in r.csvs:
        _out(f"整形済み CSV   : {p}")
    _out(f"変更ログ       : {r.changes_csv}  (修正 {len(r.changes)} 件 / 要確認 {len(r.warnings)} 件)")
    _review_text(r)
    _out("")
    _out(score_text(before, after))
    return 0


def cmd_merge(a):
    from .merge import merge_files
    r = merge_files(a.files, a.out, stem=a.name, drop_hidden=a.drop_hidden, melt=not a.no_melt, write_csv=not a.no_csv,
                    notes=a.notes, variants=a.variants, totals=a.totals)
    after = score(diagnose(r.xlsx))
    if a.json:
        _out(json.dumps({"xlsx": str(r.xlsx), "csv": [str(p) for p in r.csvs], "changes_csv": str(r.changes_csv), "merged_groups": r.groups,
                         "unmerged_tables": r.unmerged, "changes": len(r.changes), "warnings": len(r.warnings),
                         "review_items": _review_items(r), "score_after": after.as_dict()}, ensure_ascii=False, indent=2))
        return 0
    _out(f"結合済み Excel : {r.xlsx}")
    for p in r.csvs:
        _out(f"結合済み CSV   : {p}")
    _out(f"変更ログ       : {r.changes_csv}  (記録 {len(r.changes)} 件 / 要確認 {len(r.warnings)} 件)")
    _out(f"結合した表 {r.groups} 個 / 結合せず別シートに残した表 {r.unmerged} 個")
    _review_text(r)
    _out("")
    _out(score_text(after))
    return 0


def cmd_gui(a):
    from .gui import serve
    serve(port=a.port, open_browser=not a.no_browser)
    return 0


def cmd_score(a):
    before_d = diagnose(a.file)
    if a.after:
        after_d = diagnose(a.after)
    elif a.compare:
        tmp = Path(a.out) if a.out else Path(tempfile.mkdtemp(prefix="kami-"))
        after_d = diagnose(fix(a.file, tmp, variants=a.variants, totals=a.totals).xlsx)
    else:
        after_d = None
    b = score(before_d)
    s = score(after_d) if after_d else None
    if a.json:
        _out(json.dumps({"before": b.as_dict(), "after": s.as_dict() if s else None}, ensure_ascii=False, indent=2))
    else:
        _out(score_text(b, s))
    return 0


def cmd_explain(a):
    d = diagnose(a.file)
    tmp = Path(tempfile.mkdtemp(prefix="kami-"))
    r = fix(a.file, tmp)
    ad = diagnose(r.xlsx)
    if a.xai:
        from .xai import explain_with_xai
        payload = {"diagnosis": _diag_json(d), "after": _diag_json(ad), "changes": len(r.changes),
                   "warnings": [w.__dict__ for w in r.warnings]}
        _out(explain_with_xai(payload, model=a.model))
        return 0
    _out(explain_text(d, ad, r, score(d), score(ad)))
    return 0


def cmd_rules(a):
    if a.json:
        _out(json.dumps([{**r.__dict__, "citations": [c.__dict__ for c in r.citations]} for r in RULES.values()],
                        ensure_ascii=False, indent=2))
        return 0
    _out(f"出典: {GYOUSEI['title']}\n      {GYOUSEI['url']}\n      {SOUMU['title']}\n      {SOUMU['url']}\n"
         f"      配点: {HARUNOBU['url']}\n")
    for r in RULES.values():
        flag = "" if r.implemented else " (未実装・採点対象外)"
        _out(f"{r.id} [{r.severity}] {r.name}{flag}" + (f"  総務省{r.soumu_item}" if r.soumu_item else ""))
        for c in r.citations:
            src = "ルール" if c.source == "gyousei2026" else "総務省"
            _out(f"    {src} p.{c.page}: 「{c.quote}」")
        if r.note:
            _out(f"    kami: {r.note}")
    return 0


def cmd_demo(a):
    from .samples import make_demo
    out = Path(a.out)
    out.mkdir(parents=True, exist_ok=True)
    p = make_demo(out / "kami_demo.xlsx")
    _out(f"デモ用の神エクセルを作成しました: {p}")
    _out(f"次に試す: kami diagnose {p}  /  kami fix {p} -o {out / 'fixed'}  /  kami score {p} --compare")
    return 0


def _fix_opts(p):
    p.add_argument("--variants", choices=["safe", "all", "off"], default="safe",
                   help="表記ゆれ(L2-04): safe=安全なものだけ自動統一(既定) / all=提案も適用 / off=何もしない")
    p.add_argument("--totals", choices=["flag", "separate", "off"], default="flag",
                   help="合計・小計の行と列: flag=残して要確認に記録(既定) / separate=内訳の和と一致したものを別シートへ / off")


def build_parser():
    ap = argparse.ArgumentParser(prog="kami", description="神エクセルを機械可読性ルールで診断・修正・採点します。")
    ap.add_argument("--version", action="version", version=f"kami-excel {__version__}")
    sub = ap.add_subparsers(dest="cmd", required=True)
    p = sub.add_parser("diagnose", help="問題点をセル単位で一覧表示")
    p.add_argument("file")
    p.add_argument("--json", action="store_true")
    p.add_argument("--max", type=int, default=8, help="ルールごとの表示件数")
    p.add_argument("--strict", action="store_true", help="問題があれば終了コード1(CI用)")
    p.set_defaults(fn=cmd_diagnose)
    p = sub.add_parser("fix", help="整形済み xlsx/CSV と変更ログを出力(元ファイルは変更しない)")
    p.add_argument("file")
    p.add_argument("-o", "--out", default="kami-out")
    p.add_argument("--drop-hidden", action="store_true", help="非表示の行・列を削除する(既定は表示して残す)")
    p.add_argument("--no-melt", action="store_true", help="横持ち→縦持ち変換をしない")
    p.add_argument("--no-csv", action="store_true")
    p.add_argument("--notes", choices=["sheet", "csv"], default="sheet",
                   help="注記の出力先: sheet=「注記」シート(既定) / csv=別ファイル(xlsx はデータのみ)")
    _fix_opts(p)
    p.add_argument("--json", action="store_true")
    p.set_defaults(fn=cmd_fix)
    p = sub.add_parser("merge", help="同じ形式の複数ファイル・シートを出典列つきの1つの表に結合(フォルダも指定可)")
    p.add_argument("files", nargs="+")
    p.add_argument("-o", "--out", default="kami-out")
    p.add_argument("--name", default="merged", help="出力ファイル名の頭")
    p.add_argument("--drop-hidden", action="store_true")
    p.add_argument("--no-melt", action="store_true")
    p.add_argument("--no-csv", action="store_true")
    p.add_argument("--notes", choices=["sheet", "csv"], default="sheet")
    _fix_opts(p)
    p.add_argument("--json", action="store_true")
    p.set_defaults(fn=cmd_merge)
    p = sub.add_parser("gui", help="ブラウザの画面で使う(ドラッグ&ドロップ。ファイルはPCの外に出ません)")
    p.add_argument("--port", type=int, default=8765)
    p.add_argument("--no-browser", action="store_true")
    p.set_defaults(fn=cmd_gui)
    p = sub.add_parser("score", help="採点(--compare で修正前後を比較)")
    p.add_argument("file")
    p.add_argument("--after", help="修正後のファイルを指定して比較")
    p.add_argument("--compare", action="store_true", help="kami fix を一時フォルダで実行して比較")
    p.add_argument("-o", "--out", help="--compare の出力先")
    _fix_opts(p)
    p.add_argument("--json", action="store_true")
    p.set_defaults(fn=cmd_score)
    p = sub.add_parser("explain", help="担当者向けのやさしい説明(既定はAPIを使わない)")
    p.add_argument("file")
    p.add_argument("--xai", action="store_true", help="xAI API で説明文を生成(XAI_API_KEY が必要・有料)")
    p.add_argument("--model", default=None)
    p.set_defaults(fn=cmd_explain)
    p = sub.add_parser("rules", help="実装しているルールと出典を表示")
    p.add_argument("--json", action="store_true")
    p.set_defaults(fn=cmd_rules)
    p = sub.add_parser("demo", help="デモ用の神エクセルを生成")
    p.add_argument("--out", default="kami-demo")
    p.set_defaults(fn=cmd_demo)
    return ap


def _utf8_stdio():
    """Windows consoles often use cp932/charmap; Japanese output must not crash the command."""
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(encoding="utf-8", errors="replace")
        except (AttributeError, ValueError, OSError):
            pass


def main(argv=None):
    _utf8_stdio()
    if argv is None:
        argv = sys.argv[1:]
        if not argv and getattr(sys, "frozen", False):  # double-clicked kami.exe: open the GUI
            argv = ["gui"]
    a = build_parser().parse_args(argv)
    try:
        return a.fn(a) or 0
    except (OSError, ValueError, RuntimeError) as e:
        sys.stderr.write(f"kami: {e}\n")
        return 2


if __name__ == "__main__":
    raise SystemExit(main())

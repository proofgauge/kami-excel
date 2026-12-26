"""Regenerate docs/SOURCES.md from src/kami_excel/rules.py (so the document can never drift from the code)."""
from pathlib import Path

from kami_excel.rules import GYOUSEI, HARUNOBU, RULES, SOUMU

JOYO = {
    "title": "常用漢字表(平成22年11月30日内閣告示第2号)",
    "url": "https://www.bunka.go.jp/kokugo_nihongo/sisaku/joho/joho/kijun/naikaku/pdf/joyokanjihyo_20101130.pdf",
}
L = []
L.append("# SOURCES — 根拠資料と引用\n")
L.append("以下は各チェックの引用元と、初回調査時の記録です。現在のリンクや PDF での照合状況は取得時期により変わります。")
L.append("`python scripts/fetch_refs.py` で取得した資料だけを `tests/test_sources.py` でページ別に照合できます。未取得の資料はスキップされます。")
L.append("PDF は `refs/` に保存し、再配布しません。配点表や JSON との照合は別の検査です。")
L.append("この文書は `python scripts/make_sources_md.py` で `rules.py` から生成しています。\n")
L.append("引用は Unicode NFKC 正規化後の文字列です(PDF が全角数字・全角括弧や CJK 部首互換文字 U+2EC4「⻄」などを使っているため)。照合時は空白・改行を無視します。\n")
L.append("## 資料\n")
L.append("| 略称 | 資料 | URL | 確認日 |\n|---|---|---|---|")
L.append(f"| ルール | {GYOUSEI['title']} | {GYOUSEI['url']} | 2026-12-09 (PDF 29頁, 作成 2026-04-10) |")
L.append(f"| 総務省 | {SOUMU['title']} | {SOUMU['url']} (報道資料: {SOUMU['press']}) | 2026-12-09 (PDF 22頁) |")
L.append(f"| 配点 | {HARUNOBU['title']} | {HARUNOBU['url']} / {HARUNOBU['scoring_url']} | 2026-12-09 (リポジトリ最終更新 2026-11-20) |")
L.append(f"| ルールID | デジタル庁 機械可読形式のルール (machine-readability-rules.json, PDL1.0) | {HARUNOBU['rules_json']} | 2026-12-09 |")
L.append(f"| 旧字体の対応表 | {JOYO['title']} 本表 | {JOYO['url']} | 2026-12-09 (PDF 164頁) |\n")
L.append("ページ番号は PDF のページ番号(1始まり)です。総務省資料は PDF の p.N が印刷ページ「- N-1 -」に当たります。\n")
L.append("## Harunobu について(調べた結果)\n")
L.append("- デジタル庁 Fact & Data Unit が公開した「機械可読性ルール判定ツール」のサンプル実装(開発名 Harunobu)。コードは MIT、ルール本文(JSON/CSV)とドキュメントは公共データ利用規約第1.0版(PDL1.0)。")
L.append("- Excel/CSV をレベル1〜3ごとに100点満点で決定論的に採点。各ルールに FATAL/CRITICAL/MAJOR/MINOR の重大度があり、FATAL 不合格でそのレベルは0点、それ以外は固定減点(L1: 10/5/2, L2: 40/30/10, L3: 15/10/5)。AI(Gemini/OpenAI/Anthropic)による補完は任意。")
L.append("- README は「配点や判定ロジックはサンプル実装として独自に開発されたもので、政府の公式見解を示すものではない」と明記。L3-02, L3-03, L3-07, L3-08 は判定対象外。")
L.append("- kami は**配点式と重大度だけ**を公開ドキュメントから採用し、判定ロジックは独自実装(Harunobu のコードは読んでいない・使っていない)。そのため kami の点数は Harunobu の点数ではない。")
L.append("- 実行して確認したところ、Harunobu 0.3.0 はセル結合(L1-12)を配点表の CRITICAL ではなく FATAL として扱う場合がある(出力の重大度が fatal)。kami は公開配点表どおり CRITICAL で計算している。")
L.append("- 同じく実行して確認したところ、Harunobu 0.3.0(AI オフ)は表の中の「合計」行を L1-04「テーブル外セル(others / total)」として指摘し、L2-04(表記ゆれ)は AI なしでは指摘しない。kami は合計行を採点せず参考指摘(K-01/K-02)にとどめ、L2-04 は文字列の規則で判定する。\n")
L.append("## .xls の読み込み(xlrd)\n")
L.append("- 旧形式 .xls は xlrd 2.x(PyPI `xlrd`、BSD ライセンス: Stephen John Machin らの BSD 3条項 + Roman V. Kiseliov の BSD。MIT と両立)で読む。依存に加えたのは読み込みだけで、xlrd のコードは同梱・改変していない。")
L.append("- xlrd はセルの計算結果(キャッシュ値)しか返さないため、.xls では数式(L2-06)を検出できない。そのため .xls では L2-06 を「判定した」ことにしない。")
L.append("- ルール L1-01 の原文は「Excel(.xlsx)」と書いているため、.xls は L1-01 不合格(FATAL)として扱い、`kami fix` が .xlsx で保存し直す。これは原文の字義どおりの読みで、「.xls も Excel だから合格」という読み方もありうる(その場合は L1-01 を無視すればよい)。\n")
L.append("## 旧字体の対応表(kyujitai.py)\n")
L.append("- 常用漢字表本表の「新字(旧字)」から、前書き6「丸括弧に入れて添えたものは、いわゆる康熙字典体である。」にあたる旧字を機械的に抜き出した 297 組。同形で符号位置だけ違うもの、1つの新字に旧字が複数対応するものは除外。`tests/test_sources.py` が PDF を開いて全組が本表にあることを確認する。")
L.append("- 表記ゆれ(L2-04)の「安全」区分でのみ使う。人名・住所などの自由記述の列には適用しない(「齋藤」と「斎藤」は別の姓でありうるため)。\n")
L.append("## ルール別の引用\n")
for r in RULES.values():
    tag = "" if r.implemented else " / **未実装(採点対象外)**"
    lv = f"レベル{r.level}" if r.level else "参考(採点なし)"
    L.append(f"### {r.id} {r.name} — {lv} / {r.severity}{tag}")
    for c in r.citations:
        src = "ルール" if c.source == "gyousei2026" else f"総務省 {c.item}"
        L.append(f"- {src}, PDF p.{c.page}: 「{c.quote}」")
    if r.note:
        L.append(f"- kami の判定方法: {r.note}")
    L.append("")
L.append("## kami の解釈であって資料に書かれていないもの\n")
L.append("- 機種依存文字の範囲(丸数字・ローマ数字・囲み文字・組文字など Unicode の特定ブロック)。資料は文字の一覧を示していない。①→(1) の置換は、資料 p.12 の CSV 修正例「収納済額(1)」に合わせた。")
L.append("- 1文字1セル(例:「課」「長」)を L1-12 で扱うこと。根拠は総務省1-4の「セルの結合又は不必要な分離を行わないこと」。")
L.append("- 表・タイトル・注記の境界の推定(空白で区切られた値のかたまりを表とみなすなど)はすべて kami 独自のヒューリスティック。")
L.append("- 「注記」シートをデータとして採点しないこと。総務省1-3が注釈の記載方法として「注釈を別シートに記載する」を認めていることによる。")
L.append("- 都道府県コード(01〜47)は JIS X 0401 の都道府県コード。市区町村コードは同梱していない。")
L.append("- **表記ゆれ(L2-04)**: 原文は例として「取組済」「取り組み済み」「取組み済」を挙げるだけで、何を同じ表記とみなすかの基準は書いていない。kami の区分(全角半角・空白・旧字体・法人格の略記=安全/ひらがなカタカナ・大小文字・送り仮名・長音・前株後株=提案のみ)と、回答らしい列だけを対象にする条件(異なる値が12個以下、または行数の半分以下)は kami 独自。法人格の略記は株式会社・有限会社・合同会社・合資会社と(株)(有)(合)(資)の4組だけを辞書に持つ(資料に一覧はない)。送り仮名は「ひらがなを抜くと同じになり、かつ一方が他方の部分列である」ときだけ同じとみなす(落ちる/落とす は別の語として残す)。")
L.append("- **合計行・小計行(K-01/K-02)**: ルールは合計行を禁止も要求もしていない(修正例にも合計行が残る)。ラベルが合計らしい行・列を、実際に足して確かめる kami 独自の参考指摘で、点数には入れない。ラベル(合計・小計・総計・総数・計・男性計など)、一致の許容差(整数で100以上の値は±1か項数の半分のうち大きい方、それ以外は項数×0.01)、「合計が内訳の連続した一部の和と一致する=その外の行が足されていない」という合計範囲漏れの見分け方はすべて kami 独自。「全国」「全体」は内訳が全部載っているとは限らないため、足して合うときだけ合計とみなす。")
L.append("- 複数ファイルの結合(`kami merge`): 列名が(空白・全角半角を無視して)同じ表だけを結合する。資料に規定はない。")
Path(__file__).resolve().parents[1].joinpath("docs", "SOURCES.md").write_text("\n".join(L) + "\n", encoding="utf-8")

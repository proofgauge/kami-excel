# kami-excel — 神エクセルを「機械が読める表」に直して、直ったことを点数で示す

`kami` は、行政や社内でよく見る「神エクセル」(セル結合・1文字1セル・均等割付の空白・1シートに複数の表・
文字の数値・和暦・横持ち…)を、

1. **診断** — どのセルが、公開ルールのどの項目に反しているかを日本語で示す(根拠の頁と原文つき)
2. **修正** — 安全に直せるものだけを直し、縦持ちの tidy な xlsx / CSV と変更ログを出す(元ファイルは変更しない)
3. **採点** — 修正前と修正後をレベル1〜3の100点満点で比べる

Python ライブラリ兼コマンドラインツールです。Windows / macOS / Linux で動き、依存は `openpyxl` と、旧形式の読み込み用の `xlrd` です。
ファイルを外部に送りません(任意の `--xai` を除く)。

```text
$ kami score kami_demo.xlsx --compare
採点 修正前 → 修正後(Harunobu 公開の配点式で計算。判定ロジックは kami 独自)
  レベル1 閲覧・転記可能        0 →   98
  レベル2 集計・分析可能        0 →   60      ← 表記ゆれの「提案」1件が人の確認待ち(下記)
  レベル3 連携・自動化可能      0 →   90
  総務省チェック項目(クリア数)  3/15 → 14/15

$ kami score kami_demo.xlsx --compare --variants all     # 提案(送り仮名の統一)も適用すると
  レベル2 集計・分析可能        0 →  100
```

| 修正前(デモの神エクセル) | 修正後(kami fix の出力) |
|---|---|
| ![before](demo/screenshots/before-1.png) | ![after](demo/screenshots/after-1.png) |

デモの全出力は [`demo/`](demo/) にあります(`demo/terminal/*.txt` が実際の端末出力、`demo/fixed/` が修正結果と変更ログ)。
デモのデータはすべて架空です。レベル2が100点でないのは、**ルール自身が例に挙げる「取組済/取り組み済み/取組み済」**を、
kami が勝手には統一しないためです(下の「表記ゆれ」を参照)。

## 桁数の多い番号と出力の更新

CSV や文字列セルのうち、先頭にゼロがある番号、整数部が 16 桁以上の値、Excel の有効数字 15 桁を超える値は文字列のまま残します。
元のブックですでに数値に変換されて失われた桁は復元できません。CSV を表計算ソフトで開く場合は番号の列を文字列として取り込んでください。

変換後の Excel と CSV をすべて準備してから順番に更新します。ファイルのロックなどで置き換えに失敗すると、更新済みのファイルを元に戻します。
出力先に旧ファイルの控えを置ける空き容量が必要です。同時編集や電源断、復元中の再障害は対象外です。

### 先頭の明細・空欄・単位を確認する

| 元の表 | 出力と確認のポイント |
|---|---|
| 最初の明細は「東」で件数が空欄、次の明細は「西」で件数が 0 | 東の行を残し、空欄と 0 を区別します。先頭の値が「00123」「集計中」、長い番号や計算結果のない数式でも、数値化できないことだけで見出しにはしません。 |
| 甲の会員番号が「00123」で、次の乙の会員番号が空欄 | 乙の番号は空欄のままです。元の表で番号を確認してください。結合された番号は結合範囲に展開し、「〃」「同上」は上の値が分かる場合に限り置き換えます。 |
| 「売上(千円)」に「1000円」と「20」がある | その列の「1000円」と「20」は元のままです。換算が必要か元資料で確認してください。「売上(円)」の「1000円」は数値の 1000 にできます。 |

見出しは、結合範囲や上段の共通項目と下段の内訳、単位の行などを手がかりに判定します。
先頭の行が下段の項目名か明細か判断できない場合は、明細として残し、元のセル位置を「要確認」に記録します。
折り返した表は見出しの段数・内容がすべて一致するときに続きとして扱います。

`kami diagnose --json` の `review_items` には、見出し境界や番号の空欄など、違反とは断定できない箇所が入ります。
これらだけでは減点せず、`--strict` も失敗しません。文字列の数値に単位の食い違いがある場合は、数値属性の問題（L2-01）として `issues` に記録します。

## 根拠にしている公開ルール

- 「行政データにおける機械可読性に関するルール」(令和8年3月31日 各府省庁DX推進連絡会議・デジタル社会推進会議幹事会決定)
  https://www.cas.go.jp/jp/seisaku/digital_gyozaikaikaku/pdf/gyouseidata_rule.pdf
- 総務省「統計表における機械判読可能なデータ作成に関する表記方法」(2020年12月18日)
  https://www.soumu.go.jp/main_content/000723626.pdf
- 採点の式と各ルールの重大度: デジタル庁「Harunobu」の公開ドキュメント
  ([配点表](https://github.com/digital-go-jp/machine_readability_rule/blob/main/docs/rule_scoring_table.csv) /
  [スコアリング](https://github.com/digital-go-jp/machine_readability_rule/blob/main/docs/guides/scoring.md))

各チェックの出典(PDF の頁と原文の引用)は [`docs/SOURCES.md`](docs/SOURCES.md) と `kami rules` に全部あります。
引用箇所を照合するテストは `tests/test_sources.py` にあります。未取得の資料だけをスキップします。
`python scripts/fetch_refs.py` は Poppler の `pdftotext` を使います。資料の一部を取得できなければ終了コード1を返しますが、取得できた資料は検査できます。`python -m pytest -q -rs tests/test_sources.py` で未確認の資料名を確認してください。

### 配点の照合を手元で再現する

`python -m pip install -e ".[test]"` で準備し、デジタル庁が公開した
[配点表の検証対象版](https://github.com/digital-go-jp/machine_readability_rule/blob/bf1ae3fd587528cd4390454cb2d9e3dccab86e1e/docs/rule_scoring_table.csv)
を CSV として保存します。別の版も同じ列形式なら比較できます。

```sh
python scripts/check_scoring.py rule_scoring_table.csv
```

この版では、採点対象30件の ID・レベル・重大度・減点（強制0点を含む）が一致します。助言のみの K-01 と K-02 は対象外です。
コマンドは手元の CSV だけを読みます。一致は終了コード0、値の差や ID の重複・過不足は1、読み取りや形式のエラーは2です。
判定ロジックや PDF の引用文の正しさは、配点の一致からは判断できません。

### ルール本文の差を調べる

同じ版の[公開ルール本文](https://github.com/digital-go-jp/machine_readability_rule/blob/bf1ae3fd587528cd4390454cb2d9e3dccab86e1e/machine-readability-rules.json)
を UTF-8 の JSON で保存し、次のコマンドを実行します。

```sh
python scripts/check_rule_quotes.py machine-readability-rules.json --json
```

ID ごとにレベルと引用文を確認します。空白を取り除き、Unicode の NFKC 正規化をしたうえで、引用文が説明に含まれるかを検査します。
ファイルの上限は 4 MiB です。終了コードは一致が 0、差異が 1、入力のエラーが 2 です。本文やファイルの中身は出力しません。

上記の版では 30 件中 29 件が一致します。L3-05 は JSON が「準する」、kami の引用が「準拠する」で終了コードは 1 です。
[デジタル庁の会議資料 4-2](https://www.digital.go.jp/councils/social-promotion-executive/256dcba6-b936-4031-b88d-3abb27e27f9b) の案の 24 ページでは、
画面上で「準拠する」と読める箇所がテキスト抽出時に「準 する」となりました。欠けた文字を自動補完すると差異を見逃すため、そのまま報告します。
決定版のページ確認には決定版の PDF が必要です。会議資料の案や JSON を代用していません。

### Harunobu との関係

Harunobu はデジタル庁が公開した採点ツールのサンプル実装です(コード MIT、ルール本文 PDL1.0)。採点はできますが修正はしません。
kami は Harunobu の**公開ドキュメントにある配点式と重大度だけ**を使い、判定ロジックは独自に書いています(Harunobu のコードは使っていません)。
したがって **kami の点数は Harunobu の点数ではありません**。参考として、同じファイルを Harunobu 0.3.0(AI 補完オフ)でも採点しました:

| ファイル | kami 修正前 → 修正後 (L1/L2/L3) | Harunobu 修正前 → 修正後 (L1/L2/L3) |
|---|---|---|
| デモの神エクセル | 0/0/0 → 98/60/90 (`--variants all` で 98/100/90) | 0/0/0 → 95/100/70 |
| 厚労省 厚生統計要覧 第1-2表 | 75/0/0 → 100/100/90 | 75/0/0 → 100/100/90 |
| 厚労省 厚生統計要覧 第1-5表 | 65/0/0 → 100/100/90 | 0/0/0 → 100/100/100 |
| 厚労省 厚生統計要覧 第1-13表 | 65/0/0 → 100/100/80 | 0/0/0 → 100/0/80 ※ |

※ Harunobu は「注記」シートもデータ表として採点し、注記の文章を「数値列に文字列が混在」と判定するため L2 が0点になります。
`kami fix --notes csv` で注記を別ファイルに出すと、Harunobu の採点は 1-13 が 100/100/90、デモが 95/100/80 になります。
そのほか Harunobu は表の中の「合計」行を L1-04(表外のセル)として指摘し、表記ゆれ(L2-04)は AI なしでは指摘しません。
公開の厚労省ファイルはテスト用に手元で取得したもので、リポジトリには含めていません。

## はじめての方へ — 画面(ブラウザ)で使う

コマンドを打たなくても、**ブラウザの画面にファイルをドラッグ&ドロップするだけ**で使えます。ファイルはこのパソコンの外には送られません
(画面は自分のパソコン内でだけ動き、ネットワークには出ません)。

![画面](demo/screenshots/gui-2.png)

### Windows

1. [python.org のダウンロードページ](https://www.python.org/downloads/) から Python 3.10 以上を入れます。インストーラの最初の画面で **「Add python.exe to PATH」にチェック**を入れてください。
2. このリポジトリの緑の **Code** ボタン → **Download ZIP** でダウンロードし、右クリック →「すべて展開」します(Git が使える方は `git clone` でも構いません)。
3. 展開したフォルダの **`kami-setup-windows.bat` をダブルクリック**します(最初の1回だけ。必要な部品を自動で入れます)。
4. 以後は **`kami-gui.bat` をダブルクリック**すると、ブラウザに kami の画面が開きます。ファイルをドラッグ&ドロップして「整形する」を押すと、
   点数(修正前→修正後)と、人の確認が必要な点、整形済みファイルのダウンロードが出ます。終わるときは黒い窓を閉じます。

- 初回起動時に「Windows によって PC が保護されました」と表示された場合は、「詳細情報」を押してから「実行」を押すと起動します。
- うまくいかないときは、アドレスバーに `cmd` と打って Enter でコマンドプロンプトを開き、`python -m pip install .` のあと `python -m kami_excel gui` を試してください。
- **Python を入れたくない方向けの `kami.exe`(1ファイル、ダブルクリックで画面が開く)** は、[Releases](https://github.com/proofgauge/kami-excel/releases/tag/v0.2.0) の
  **[kami-excel-v0.2.0-windows-x64.zip](https://github.com/proofgauge/kami-excel/releases/download/v0.2.0/kami-excel-v0.2.0-windows-x64.zip)** にすぐ使える形で入っています。
  zip を展開して `kami.exe` をダブルクリックしてください。**Windows で動作確認済み**です。
  自分で作る場合は、[`packaging/build_windows_exe.bat`](packaging/build_windows_exe.bat) か GitHub Actions の `build-windows-exe` で作れます。

### macOS / Linux

```bash
python3 -m pip install .      # このフォルダで
kami gui                      # ブラウザが開きます(または kami-gui.command をダブルクリック)
```

## コマンドで使う

```bash
pip install git+https://github.com/proofgauge/kami-excel
kami demo --out demo                      # 架空の神エクセルを作る
kami diagnose demo/kami_demo.xlsx         # 問題をセル単位で(根拠つき)
kami fix demo/kami_demo.xlsx -o fixed     # 整形済み xlsx / CSV / 変更ログ(.xls も読めます)
kami score demo/kami_demo.xlsx --compare  # 修正前後の採点
kami merge 2021.xlsx 2022.xlsx 2023.xlsx -o out    # 同じ形式の複数ファイルを出典列つきの1表に(フォルダも指定可)
kami explain demo/kami_demo.xlsx          # 担当者向けのやさしい説明(APIを使わない)
kami gui                                  # ブラウザの画面
kami rules                                # 実装しているルールと出典
```

主なオプション: `--json`(機械向け出力)、`--strict`(問題があれば終了コード1。CI のゲートに)、
`fix --drop-hidden`(非表示行・列を削除。既定は残す)、`fix --no-melt`(縦持ち変換をしない)、`fix --notes csv`、
`fix --variants safe|all|off`(表記ゆれ。既定 safe=安全なものだけ自動で直す)、
`fix --totals flag|separate|off`(合計行・列。既定 flag=残して要確認に記録)。

Python から:

```python
from kami_excel import diagnose, fix, merge_files, score
d = diagnose("report.xlsx")
for issue in d.issues:
    print(issue.rule, issue.sheet, issue.cell, issue.message)
for warning in d.warnings:
    print(warning.rule, warning.sheet, warning.cell, warning.action)
r = fix("report.xlsx", "out")
print(score(d).levels[1].score, "→", score(diagnose(r.xlsx)).levels[1].score)
merge_files(["a.xlsx", "b.xls"], "out")
```

## 何を直すか(安全に直せるものだけ)

| ルール | 修正内容 |
|---|---|
| L1-12 セル結合 / 1文字1セル | 結合を解除し同じ値を各セルへ。1文字ずつに分かれた項目名は、右のデータが結合セルの複製か空欄のときだけまとめる。「男」「女」などの分類は分けて残す |
| L1-02 / L1-03 複数の表・分断 | 表ごとに別シートへ。表の途中の空白行・空白列を削除。折り返された表をつなぐ |
| L1-04 / L1-10 表の外の情報・図形 | タイトル・注記・メモ・テキストボックスの文字を「注記」シートへ移す(消さない) |
| L1-06 体裁用の空白・改行 | 「伊 勢 市」→「伊勢市」、「鎮痛剤⏎A-1」→「鎮痛剤A-1」(資料の修正例どおり)。人名の「山田 太郎」は残す |
| L1-08 機種依存文字 | ①→(1)、㈱→(株)、㍻→平成 など |
| L1-11 書式で区別 | 色・太字の情報を「書式メモ」列に文字で残す |
| L2-01 文字の数値 | 「１,２３４」「▲50」「12.5%」「2,000円※1」→ 数値。単位は項目名へ、注記記号は「_注記」列へ。項目名とセルの単位が異なる列は数値化しない。項目名に単位がなくセル間で単位が混じる場合は、単位付きの値を残す |
| L1-07 1セル2データ | 「1,200(300)」のような値を2列に分割。「1,2(3,4)」など桁区切りが不正な場合は分割を保留 |
| L2-02 省略 | 「〃」「同上」や、階層の上位項目の空欄を上の行の値で補完。番号・コードの空欄や合計行の空欄は補完しない |
| L2-03 複数行の項目名 | 「人口_男(人)」のような1行の一意な項目名に |
| L2-04 表記ゆれ | 回答らしい列の中の全角/半角・空白・旧字体(常用漢字表)・「(株)/株式会社」を統一(安全。自動)。ひらがな/カタカナ・大小文字・送り仮名・長音・前株後株は**提案のみ**(`--variants all` で適用) |
| L2-05 その他(詳細) | 「その他」と詳細を別の列に |
| L2-06 数式 | Excel が保存した計算結果で置換(保存値がなければ置換せず要確認) |
| L3-01 | 1行目が項目名、2行目からデータの形で出力 |
| L3-04 単位 | 「(単位：トン)」の注記やセル内の単位を項目名に反映 |
| L3-05 和暦 | 令和5年→2023年、R5.10.1→2023-10-01。元の和暦は「_和暦」列に残す(資料が認める「和暦に西暦を併記」) |
| L3-06 都道府県 | 「東京」→「東京都」、都道府県コード(01〜47)列を追加 |
| L3-09 横持ち | 年・年度が横に並ぶ表を「時点」列の縦持ちに。時点と項目が重複する場合や、同じ項目で単位が異なる場合は横持ちを保持 |
| L1-01 .xls | 旧形式の .xls を読み、.xlsx で保存し直す(xlrd を使用) |
| 参考 K-01/K-02 合計・小計 | 合計行・列を見つけ、実際に足して内訳と合うか確かめる。既定は残して「要確認」に記録、`--totals separate` で内訳と一致したものを別シートへ分ける。合わないものは動かさず「合計範囲漏れの疑い」として報告(点数には入れない) |
| 書式 | 数値の表示形式(`#,##0` など)は引き継ぎ、見出し行は太字・先頭行固定・フィルター付き。色・罫線は引き継がない(色の意味は「書式メモ」列に文字で残す) |

すべての変更は `*_changes.csv` に「修正」または「要確認」として1件ずつ記録されます。

### 表記ゆれ(L2-04)の考え方

ルールの原文(p.21)は「選択肢回答は…表記揺れのない統一された文字列(「取組済」、「検討中」等)で一貫して表記」と言い、
例として「取組済 / 取り組み済み / 取組み済」を挙げます。何を同じ表記とみなすかの基準は書かれていないので、kami は2段階に分けています。

- **安全(自動で直す)**: 全角/半角(`ＡＢ`/`AB`)、空白の有無、旧字体と新字体(`國立`/`国立`。常用漢字表の対応表297組)、
  法人格の略記(`(株)トヨタ`/`株式会社トヨタ`/`㈱トヨタ`)。意味が変わらない違いだけです。
- **提案のみ(人が決める)**: ひらがな/カタカナ(`はい`/`ハイ`)、英字の大小文字、送り仮名(`取組済`/`取り組み済み`)、
  長音(`サーバー`/`サーバ`)、前株/後株。ほぼ確実に同じですが、別の回答かもしれないので `要確認` に「〇〇に統一する提案」として残し、
  `kami fix --variants all`(画面では「提案も自動で適用する」)で適用します。`落ちる`/`落とす` のような別の語は統一しません。
- **対象の列**: 異なる値が少ない文字列の列(回答らしい列)だけ。氏名・住所・備考や、ほぼ全部が違う値の列には触りません。
- 同義語(「実施済」と「取組済」)は分かりません。語彙辞書は持っていないためです。

### 合計行・小計行(参考指摘 K-01 / K-02)

ルールは合計行を禁止も要求もしていません(ルール自身の修正例にも合計行が残っています)。ただ、合計が明細と同じ表にあると、後で足したり
ピボットにかけたりしたときに二重に数えられます。そこで kami は **ラベル(合計・小計・総計・総数・計・男性計…)と、実際に足して合うか**の両方で合計行・列を見つけます。

- 内訳の和と一致 → 「合計行があります」(既定は残す。`--totals separate` で別シートへ)
- 一致しない → **合計範囲漏れの疑い**。たとえば `=SUM(B2:B3)` が1行足りないとき「『愛知』の行が合計に足されていない可能性」まで示します(動かさず残す)。
- 点数には入れません。「全国」などは内訳が全部載っているとは限らないので、足して合うときだけ合計とみなします。

### 複数ファイルの結合(`kami merge`)

年ごとのファイルや支店ごとのシートを先に整形し、列の並びが違っても項目名で対応付けます。
結合表の先頭2列に `出典ファイル`・`出典シート` が入ります。既に同じ項目名があれば、新しい出典列に `_2` などを付けます。
表記ゆれの修正対象に、この2列は含めません。

次のような場合は、`*_changes.csv` の「要確認」欄と元データを照合してください。
`kami fix` と `kami merge` は数値化・数値の分割・省略の補完・見出しの判定・数式・縦持ち変換・結合について、確認が必要な箇所を表示します。
`--json` では `review_items` の `sheet`・`location`・`reason` で元の位置と理由を確認できます。すべての要確認事項は変更ログに残ります。

| 入力例 | 処理結果 | 確認すること |
|---|---|---|
| 同じ表に「売上Ａ」と「売上A」がある | 空白の除去と Unicode 正規化 (NFKC) で区別できないため別シートに残す | それぞれの意味が分かる別の項目名を付ける |
| 項目名が重複または空欄で仮の名前が付いた | 仮名や自動で付いた番号に頼って結合せず、別シートに残す | 元の見出しを確認してから再実行する |
| 「2024年(人)」「2024年(世帯)」が同じ表にある | 時点だけでは項目が決まらないため横持ちを保つ | 「2024年_人口(人)」「2024年_世帯数(世帯)」のように指標を明記する |
| 「2024年(人)」「2025年(千人)」や単位なしの列が混じる | 単位を推測したり換算したりせず横持ちを保つ | 単位と数値の両方を照合して揃える |

- 項目名や単位の注記とセルの単位が食い違う場合、その表の合計の検算・分離、縦持ち変換、他の表との結合を保留します。
  同じ列で「12.5%」と 0.25 のような小数が混じる場合や、Excel のパーセント表示と通常の数値が混じる場合も、倍率を確認してください。
- 上記の食い違いがなく、時点や項目の重複などで横持ちを保った表は、項目名が一対一で対応する場合に結合できます。
  縦持ちにした表では数値の脚注を末尾の「項目名_注記」列に分けます。変換を止めるには `--no-melt`、画面では「年度などの列を横に並べたまま残す」を選びます。
- `--totals separate` で分けた合計行・合計列は、結合後も明細と別の表に残ります。
- 同名の入力は出典を区別できないため処理を止めます。入力の重複やファイル名を確認してください。
  フォルダ単位の結合では出力先に別のフォルダを指定します。前回の結果を混ぜないよう、空の出力先を推奨します。
- 書き出し前に出力名と入力ファイルの衝突を検査します。変換中に Excel の文字数などの上限を超えた場合は、既存の出力を置き換えずに終了します。
  保存時の置換はファイル単位です。ファイルが開いたままなどで置換に失敗した場合は、空のフォルダで再実行してください。
- Excel で確認する場合は `*_tidy.xlsx` を開いてください。CSV は文字列の型を保持できず、表計算ソフトによっては先頭のゼロが消えたり、`=` から始まる値が数式扱いされたりします。CSV を取り込む場合は対象列の型を「文字列」に指定してください。

**検証方法**　`python -m pip install -e ".[test]"` の後に `python -m pytest -q tests/test_record_boundaries.py tests/test_preserve_columns.py tests/test_xls_merge_gui.py` を実行します。
架空の表を生成し、Excel・CSV・ダウンロード用 ZIP を読み直して、数値や出典の対応、入力の保全、エラー時の動作を確認します。
この説明はソース版に対応しています。配布済みの v0.2.0 の Windows 版には新しい確認処理は含まれません。

## Grok Bot で使う(API 料金なし)

[`skills/kami-excel/SKILL.md`](skills/kami-excel/SKILL.md) は Grok Bot 用のスキルです。
ユーザーが乱雑な Excel を渡すと、Bot が自分の作業環境で `kami` を実行し、診断・修正・点数と、
それをやさしい日本語で説明して返します。説明文は Bot 自身が書くので、xAI API の料金はかかりません。
実際に10件の頼みごとで試した記録（実行したコマンドと出力つき）: [`docs/grok-trial/TRIAL.md`](docs/grok-trial/TRIAL.md)。

`kami explain --xai` は任意の機能で、環境変数 `XAI_API_KEY` があるときだけ xAI API(既定モデル `grok-4.7`、
`KAMI_XAI_MODEL` で変更可)に**診断結果の要約だけ**を送って説明文を作ります。テストでは一切呼びません。

## 正直な限界

- **表の範囲の推定はヒューリスティックです。** 空白で区切られた値のかたまりを表とみなし、タイトル・注記を端からはがします。
  入れ子の表、横に並んだ別々の表、見出しが4行を超える表、**方眼紙の申請書のようなフォーム**は誤認しやすいです。
  見出しの構造が不明な表は、原則として最初の1行を見出しとみなします。出力の先頭数行を元の表と照合してください。
- **番号と単位の判定には限界があります。** 「番号」「コード」「ID」などの項目名や桁をそろえた数字が手がかりです。
  独自の略称や、表示形式だけで付けたゼロは判別できない場合があります。単位の照合対象は「円」「千円」「kg」「%」など登録済みの単位です。
  Excel のパーセント表示に使う 0.25 は CSV でも 0.25 です。CSV に表示形式は引き継がれません。
- **意味の判断はしません。** 項目名が「意味の分かる」ものか、空欄が欠損か0か(L1-09)、色の意味(L1-11)、
  非表示行が不要か(L1-13)は機械では決められないため、検出または情報の保存までで、人の確認を求めます。
- **表記ゆれ(L2-04)は規則だけで、語彙辞書がありません。** 同義語(「実施済」と「取組済」)や誤字は見つけられません。
  回答らしくない列(値がほぼ全部違う列)は見ません。送り仮名・かな・大小文字・長音は提案どまりで、既定では直さないため、
  そのままだとレベル2は100点になりません(`--variants all` で適用)。法人格の辞書は4種類だけです。
- **合計行・小計行は参考指摘です。** 点数に入りません。「再掲」や入れ子の内訳が混ざる表では内訳の和が合わず、「確認できない」と報告するだけです。
  ラベルのない合計行や、数値でない列の合計は見つけられません。数式に直接書かれた数字や、`#DIV/0!` などのエラー値の専用チェックはありません
  (エラー値は「数値の列に数値でない値」として出るだけです)。
- **.xls**: 読めますが、xlrd はセルの計算結果しか返さないため、数式の検出(L2-06)はできません(.xls では判定したことにしません)。
  パスワード付き・マクロ・図形(テキストボックス)の検出は .xlsx のみです。`.xlsb` と `.ods` は読めません。
- **結合**: 列名が同じ表だけです。列名の揺れ(「人口」と「人口(人)」)や、セル位置で決まるフォーム(申請書・日報)を集める機能はありません。
  シート間・ファイル間で単位の書き方が違うと別の表になります。
- **市区町村コード**は同梱していません。**「再掲」の行**(全国・都道府県と指定都市が同じ表に混在)は分割しません。
- **書式**は、数値の表示形式と見出しの体裁だけを引き継ぎます。色・罫線・セルの背景は引き継ぎません(色が情報を持つ表を、書式に頼らない形に直すのが目的のため)。
- **画面(GUI)**: 自分のパソコンの中でだけ動く簡易版です(127.0.0.1 だけで待ち受け、起動のたびに変わる合言葉つき)。
  進捗表示はなく、大きなファイル(数十MB)では時間がかかります。Windows 用の `.bat` と `kami.exe` は **Windows で動作確認済み**です。
- 機種依存文字の範囲や「1文字1セル」を L1-12 で扱うことなど、資料に明記がない部分は kami の解釈です([SOURCES.md](docs/SOURCES.md) 末尾に一覧)。
- 点数は Harunobu 公開の配点式による参考値で、政府の公式な評価ではありません。判定ロジックが違うので Harunobu の点数とも一致しません。
- ルール L1-01 は「Excel(.xlsx)」と書いているため、`.xls` は不合格(FATAL)にしています(「.xls も Excel」という読み方もありえます)。

## 既存ツールとの違い

| | kami-excel | IPC ととのえ | masume | Harunobu |
|---|---|---|---|---|
| 形態 | Python ライブラリ + CLI + ブラウザ画面(OSS, MIT) | Windows 版 Excel アドイン(無料, ソース非公開) | Python CLI / MCP(OSS) | Web UI / CLI(OSS, サンプル実装) |
| 対応OS | Windows / macOS / Linux / CI | Windows の Excel のみ | 全OS | 全OS |
| 目的 | 統計表を機械可読に直して採点 | 神エクセルを集計できる表に整える | 方眼紙の申請書を壊さず読み書き | ルールに沿った採点 |
| 根拠の提示 | 全指摘に資料の頁と原文 | — | — | ルールID |
| 修正 | あり(変更ログ付き) | あり | 記入のみ(表の整形はしない) | なし |
| 前後の採点 | あり | — | — | 採点のみ |
| 表記ゆれ | 安全なものは自動、他は提案 | 検出して直す | — | AI 補完のみ |
| 合計の範囲漏れ | 検出(参考・足して確認) | 検出して直す | — | — |
| 複数ファイルの結合 | 同じ列名の表を出典列つきで | 登録した書式(セル位置)のファイルを一覧に | — | — |

**ととのえに対して、kami にまだない機能**(ととのえの README にある機能と比べた正直な差):

- **方眼紙・フォーム**の自動処理と、**登録した書式のファイル(申請書・日報)を1つの一覧表にまとめる**機能。kami の結合は、すでに表になっているものの列名合わせだけです。
- Excel の中でボタン1つで使えること(kami は Excel の外で動き、整形済みファイルを別に出します)。元ファイルを直接直すモードもありません。
- 数式に直接書かれた数字やエラー値などを含む「健康診断」の網羅性(合計の範囲漏れと表記ゆれ、文字の数字、余分な空白は kami も見ます)。
- ととのえは直せる範囲が広い分、実際の現場のファイルでの実績があります。kami は公開の厚労省の統計表3本とデモで確認した段階です。

kami の強みは、OS を問わずスクリプトや CI に組み込めること、すべての指摘と修正に公開ルールの根拠があること、
修正前後を同じ物差しで採点できること、ソースが公開されていることです。

## 開発

```bash
pip install -e ".[test]"
python -m pytest -q                 # 合成フィクスチャによるテスト(ネットワーク・API なし。.xls のテストには xlwt が入ります)
python scripts/fetch_refs.py        # 任意: 資料PDFを refs/ に取得すると引用照合テストも走る
```

ライセンス: MIT(© 2026 proofgauge)。ルール本文の引用元はそれぞれの資料です。

---

## English summary (for reviewers)

**kami-excel** turns Japanese "kami Excel" spreadsheets — sheets formatted for printing, with merged cells,
one character per cell, spaces used for alignment, several tables on one sheet, numbers stored as text with
units and footnote marks, Japanese-era dates, and wide year columns — into tidy, machine-readable tables, and
**proves the improvement with a before/after score**.

- **diagnose**: every issue is reported per sheet and cell, in plain Japanese, with the exact rule it breaks.
  Each rule cites the page and a verbatim quote of the Japanese government's published rules: the 2026 Cabinet
  Secretariat/Digital Agency *Rules on machine readability of government data* and the 2020 MIC (総務省) checklist.
  A test re-opens the PDFs and checks that every quote really appears on the cited page.
- **fix**: conservative auto-fixes. It unmerges and fills cells, splits tables, removes alignment spaces, converts
  full-width numbers and Japanese-era dates, separates footnotes, units and "other (detail)" answers, and melts
  wide year columns into long format. It writes xlsx and CSV, logs every change, and never modifies the original file.
  It keeps uncertain leading records and blank identifiers, and flags them in `review_items` without scoring them as violations.
  A mismatch such as `売上(千円)` with `1000円` preserves the cell units and blocks pivoting, total checks and merging for that table.
  New in 0.2: **spelling variants** inside answer-like columns
  (full/half width, spaces, old kanji from the official 常用漢字表 table and 株式会社/(株) are fixed automatically; kana, case,
  okurigana — the rule's own example 取組済 / 取り組み済み — are only proposed), **total/subtotal rows and columns** (found by label *and* by actually
  summing; a total that does not equal its parts is reported as a probable range omission, e.g. a `SUM()` that stops one row short),
  **legacy .xls** input (xlrd, BSD), **merging same-format files** into one table with a source column, basic formatting kept in the output.
- **score**: Level 1–3 scores out of 100, using the deduction formula and severities published by the Digital
  Agency's reference scorer *Harunobu*. Detection logic is original, so a kami score is not a Harunobu score.
  As a cross-check, Harunobu 0.3.0 scores kami's output of the bundled demo at 95/100/70, up from 0/0/0,
  and kami's output for three real MHLW statistics tables at L1 = 100 (L2 = 100 for two of them; the third is 0 only because
  Harunobu scores the extra notes sheet as data).
- **Grok showcase**: a Grok Bot skill (`skills/kami-excel/SKILL.md`). A user hands the bot a messy sheet and gets
  the diagnosis, the fixed file and a plain-language explanation, at zero API cost. An optional `kami explain --xai`
  calls the xAI API (`grok-4.7` by default) when `XAI_API_KEY` is set. It sends only the diagnosis summary and is never called in tests.
- **For non-engineers**: `kami gui` opens a drag-and-drop page in the browser. It serves 127.0.0.1 only and nothing leaves the PC.
  On Windows, double-click `kami-setup-windows.bat` once and then `kami-gui.bat`, or download the ready-to-run Windows zip
  [kami-excel-v0.2.0-windows-x64.zip](https://github.com/proofgauge/kami-excel/releases/download/v0.2.0/kami-excel-v0.2.0-windows-x64.zip) from the release.
  The Windows `.bat` launchers and `kami.exe` have been checked on Windows.
- Cross-platform (Windows/macOS/Linux/CI), two small pure-Python dependencies (`openpyxl`, `xlrd`), MIT licensed.

**Why it matters.** Japanese ministries are to apply the new machine-readability rules, step by step, to open data created from April 2026. The rule document says: 「令和8年4月以降作成されるデータから順次取り組む」 (p.3, footnote 5).
Data users everywhere still spend hours cleaning these sheets before any analysis or AI pipeline can use them.
Existing free tools are either a Windows-only Excel add-in or a scorer that does not fix anything.

**Limitations.** Table detection is heuristic. Semantic judgments, such as blank vs zero, what a colour means, or whether a hidden
row is needed, are flagged rather than guessed. Spelling-variant detection is rule-based with no vocabulary (synonyms are invisible),
and most kana/okurigana variants are only proposed, so the demo's Level 2 stays at 60 until a person agrees (`--variants all` gives 100).
Total rows are an advisory check, not scored (the rule neither requires nor forbids them). Municipality codes are not bundled.
Compared with IPC ととのえ (a Windows-only Excel add-in), kami lacks 方眼紙/form handling and cell-position-based consolidation of registered forms.

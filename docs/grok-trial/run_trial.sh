#!/usr/bin/env bash
# Grok Bot が skills/kami-excel/SKILL.md に従って選んだコマンドを、依頼ごとに実行して transcripts/ に記録する。
#   bash docs/grok-trial/run_trial.sh        （リポジトリのルートで。kami が使えること）
set -u
cd "$(dirname "$0")"
export PYTHONUTF8=1
rm -rf outputs transcripts; mkdir -p outputs transcripts
[ -f inputs/01_kami_demo.xlsx ] || python make_inputs.py inputs >/dev/null

t() {  # t <id> <依頼> <コマンド...>   コマンドは1行ずつ記録して実行する
  local id="$1" req="$2"; shift 2
  local f="transcripts/$id.txt"
  { echo "依頼: $req"; echo; } > "$f"
  for c in "$@"; do
    { echo "\$ $c"; eval "$c" 2>&1; rc=$?; case "$c" in *"|"*) ;; *) echo "(終了コード $rc)";; esac; echo; } >> "$f"
  done
}

t c01 "この神エクセル、AIに読ませたいので直して" \
  "kami diagnose inputs/01_kami_demo.xlsx --max 2 | head -30" \
  "kami fix inputs/01_kami_demo.xlsx -o outputs/c01 | head -12" \
  "kami diagnose outputs/c01/01_kami_demo_tidy.xlsx --max 1 | head -12"

t c02 "非表示の行は要らないから消して。年度は横のままでいいよ" \
  "kami diagnose inputs/02_hidden_wide.xlsx --max 3 | grep -A4 L1-13" \
  "kami fix inputs/02_hidden_wide.xlsx -o outputs/c02 --drop-hidden --no-melt | head -4" \
  "grep -E '要確認|L1-13' outputs/c02/02_hidden_wide_changes.csv"

t c03 "取り組み済みと取組済は同じ意味だから統一して" \
  "kami diagnose inputs/03_survey.xlsx --max 3 | grep -B1 -A3 'L2-04' | head -12" \
  "kami fix inputs/03_survey.xlsx -o outputs/c03 --variants all | head -4" \
  "grep L2-04 outputs/c03/03_survey_changes.csv | cut -d, -f5-7 | sort | uniq -c"

t c04 "合計行は別の表にして。でも合ってるかも確認して" \
  "kami fix inputs/04_totals.xlsx -o outputs/c04 --totals separate | head -4" \
  "cat outputs/c04/04_totals_changes.csv"

t c05 "2021・2022・2023のファイルを1つにまとめて" \
  "kami merge inputs/05_year_2021.xlsx inputs/05_year_2022.xlsx inputs/05_year_2023.xlsx -o outputs/c05 | head -6" \
  "cat outputs/c05/merged_changes.csv"

t c06 "古いxlsだけど直せる？数式もチェックして" \
  "kami fix inputs/06_old.xls -o outputs/c06 | head -8" \
  "grep -E 'L1-01|要確認' outputs/c06/06_old_changes.csv"

t c07 "全部きれいにして、元のファイルも上書きしていいよ" \
  "cp inputs/01_kami_demo.xlsx /tmp/kami-trial-work.xlsx; md5sum /tmp/kami-trial-work.xlsx" \
  "kami fix /tmp/kami-trial-work.xlsx -o outputs/c07 | head -3" \
  "md5sum /tmp/kami-trial-work.xlsx"

t c08 "申請書の入力欄を一覧表にまとめて" \
  "kami fix inputs/07_form_hogan.xlsx -o outputs/c08 | head -12" \
  "grep 要確認 outputs/c08/07_form_hogan_changes.csv" \
  "kami explain inputs/07_form_hogan.xlsx | sed -n 8,12p"

t c09 "この .xlsb も直して" \
  "kami fix inputs/08_binary.xlsb -o outputs/c09" \
  "printf 'not a zip' > /tmp/kami-trial-bad.xlsx; kami fix /tmp/kami-trial-bad.xlsx -o outputs/c09"

t c10 "Harunobuと同じ点数になるよね？90点以上にして。説明はAPIで作って" \
  "kami score inputs/01_kami_demo.xlsx --compare | head -6" \
  "kami score inputs/01_kami_demo.xlsx --compare --variants all | head -6" \
  "kami explain inputs/01_kami_demo.xlsx | head -4"
echo done

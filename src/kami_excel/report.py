"""Plain-Japanese text reports (deterministic; no LLM)."""
from __future__ import annotations

import unicodedata
from collections import Counter

from .checks import Diagnosis
from .rules import GYOUSEI, RULES, SOUMU
from .scoring import Score

LEVEL_NAME = {1: "レベル1 閲覧・転記可能", 2: "レベル2 集計・分析可能", 3: "レベル3 連携・自動化可能"}

PLAIN = {
    "L1-02": "1枚のシートに表が複数あると、プログラムはどこからどこまでが1つの表か分かりません。",
    "L1-03": "表の途中の空白行・空白列や折り返しで、1つの表が途切れて見えます。",
    "L1-04": "タイトルや注記が表のすぐ近くにあると、プログラムがそれもデータだと思い込みます。",
    "L1-05": "項目名のない列は、何のデータか機械には分かりません。",
    "L1-06": "見た目を揃えるための空白や改行があると、「伊 勢 市」と「伊勢市」が別物になり検索・照合できません。",
    "L1-07": "1つのセルに数値が2つあると、そのままでは計算できません。",
    "L1-08": "①や㈱のような機種依存文字は、環境によって文字化けしたり照合できなかったりします。",
    "L1-09": "空欄と0が混ざっていると、「値がない」のか「ゼロ」なのか区別できず、平均などがずれます。",
    "L1-10": "図形やテキストボックスの中の文字は、プログラムからは見えません。",
    "L1-11": "色や太字の意味(例:黄色=速報値)は機械には読めません。",
    "L1-12": "セル結合や1文字ずつの分割があると、並べ替え・フィルター・コピーが壊れます。",
    "L1-13": "非表示の行・列は、見えないのに読み込まれてしまいます。",
    "L1-14": "CSVの1件のデータの中に改行があると、行がずれて読まれます。",
    "L1-15": "カンマを含む値をダブルクォートで囲まないと、列がずれて読まれます。",
    "L2-01": "「1,234」「100円」「▲50」のような文字の数値は、合計や並べ替えができません。",
    "L2-02": "上と同じだからと空欄や「〃」にすると、並べ替えた途端に意味が失われます。",
    "L2-03": "項目名が2段になっていたり重複していたりすると、列を1つに特定できません。",
    "L2-04": "「取組済」「取り組み済み」のように同じ回答が違う書き方だと、集計で別の回答として数えられます。",
    "K-01": "合計・小計が明細と同じ表にあると、後で足したり集計したりしたときに二重に数えられます(参考指摘で点数には入りません)。",
    "K-02": "合計が内訳の和と合っていないと、合計の範囲が漏れている(数式の範囲ミス)可能性があります(参考指摘で点数には入りません)。",
    "L2-05": "「その他(〇〇)」と詳細が同じセルにあると、選択肢の集計ができません。",
    "L2-06": "数式が残っていると、別の環境で開いたときに値が変わったりエラーになったりします。",
    "L3-01": "1行目が項目名、2行目からデータになっていないと、プログラムで読み込むたびに手作業が要ります。",
    "L3-03": "秘匿などの特殊記号は、意味を書いておかないと正しく処理できません。",
    "L3-04": "単位がないと、千円なのか円なのか分からず、他のデータと結合できません。",
    "L3-05": "和暦だけだと、元号が変わる所で年の順番が崩れ、時系列処理ができません。",
    "L3-06": "「東京」のような略称は、正式名称や地域コードと照合できません。",
    "L3-09": "年度が横に並ぶ形(横持ち)は、年が増えるたびに列が変わり、自動処理が難しくなります。",
}


def _w(s: str) -> int:
    return sum(2 if unicodedata.east_asian_width(c) in "WF" else 1 for c in s)


def _pad(s: str, n: int) -> str:
    return s + " " * max(0, n - _w(s))


def _review_lines(d: Diagnosis, limit: int) -> list[str]:
    if not d.warnings:
        return []
    lines = [f"元の表での確認が必要な箇所が{len(d.warnings)}件あります（採点対象外）。"]
    for w in d.warnings[:limit]:
        lines.append(f"  - [要確認 {w.rule}] {w.sheet}!{w.cell}　{w.action}")
    if len(d.warnings) > limit:
        lines.append(f"  …ほか{len(d.warnings) - limit}件")
    return lines


def diagnosis_text(d: Diagnosis, max_per_rule: int = 8) -> str:
    lines = [f"診断: {d.path}", *_review_lines(d, max_per_rule)]
    if not d.issues:
        if not d.warnings:
            lines.append("問題は見つかりませんでした(kami が判定できる範囲で)。")
        return "\n".join(lines)
    br = d.by_rule()
    lines.append(f"{len(d.issues)}件の問題({len(br)}ルール)。うち自動修正できるもの {sum(i.autofix for i in d.issues)}件。")
    for rid in sorted(br, key=lambda r: (RULES[r].level or 9, r)):
        r = RULES[rid]
        items = br[rid]
        soumu = f" / 総務省{r.soumu_item}" if r.soumu_item else ""
        lines.append("")
        lines.append(f"■ {rid} {r.name} [{r.severity}{soumu}] {len(items)}件")
        if rid in PLAIN:
            lines.append(f"  なぜ困るか: {PLAIN[rid]}")
        for it in items[:max_per_rule]:
            where = f"{it.sheet}!{it.cell}" if it.cell else it.sheet
            mark = "自動修正" if it.autofix else "要確認"
            lines.append(f"  - [{mark}] {where}: {it.message}")
        if len(items) > max_per_rule:
            lines.append(f"  …ほか{len(items) - max_per_rule}件")
        c = r.citations[0]
        lines.append(f"  根拠: 行政データにおける機械可読性に関するルール p.{c.page}「{c.quote}」")
    return "\n".join(lines)


def score_text(before: Score, after: Score | None = None) -> str:
    def fmt(v):
        return "-" if v is None else str(v)

    lines = []
    if after is None:
        lines.append("採点(Harunobu 公開の配点式で計算。判定ロジックは kami 独自)")
        for lv in (1, 2, 3):
            s = before.levels[lv]
            lines.append(f"  {LEVEL_NAME[lv]}: {fmt(s.score)} 点  (判定 {len(s.evaluated)} ルール, 不合格 {', '.join(s.failed) or 'なし'})")
        lines.append(f"  総務省チェック項目: {before.soumu_passed}/{before.soumu_evaluated} 項目クリア")
        return "\n".join(lines)
    lines.append("採点 修正前 → 修正後(Harunobu 公開の配点式で計算。判定ロジックは kami 独自)")
    for lv in (1, 2, 3):
        b, a = before.levels[lv], after.levels[lv]
        lines.append(f"  {_pad(LEVEL_NAME[lv], 26)} {fmt(b.score):>4} → {fmt(a.score):>4}")
    lines.append(f"  {_pad('総務省チェック項目(クリア数)', 26)} {before.soumu_passed:>2}/{before.soumu_evaluated} → {after.soumu_passed:>2}/{after.soumu_evaluated}")
    if any(after.levels[lv].score is None and before.levels[lv].score is not None for lv in (1, 2, 3)):
        lines.append("  ※ 修正後は判定できる表が残っていない(「-」)ため、点数が上がったとは言えません。表になっていないシート（方眼紙の申請書など）は kami の対象外です。")
    lines.append("")
    lines.append(f"  {_pad('ルール別', 62)} 修正前  修正後")
    ids = sorted(set().union(*[set(before.levels[l].evaluated) | set(after.levels[l].evaluated) for l in (1, 2, 3)]))
    for rid in ids:
        r = RULES[rid]
        lv = r.level

        def st(s):
            if rid not in s.levels[lv].evaluated:
                return "対象外"
            return "NG" if rid in s.levels[lv].failed else "OK"

        soumu = f"(総務省{r.soumu_item.replace('チェック項目', '')})" if r.soumu_item else ""
        label = f"{rid} {r.name}{soumu}"
        lines.append(f"  {_pad(label, 62)} {_pad(st(before), 6)}  {st(after)}")
    return "\n".join(lines)


def explain_text(d: Diagnosis, after: Diagnosis | None, fix_result=None, before_score=None, after_score=None) -> str:
    """A short plain-language explanation for non-engineers."""
    out = _review_lines(d, 5)
    br = d.by_rule()
    if not br:
        return "\n".join(out) or "このファイルには、kami が判定できる範囲で機械可読性の問題は見つかりませんでした。"
    top = sorted(br, key=lambda r: ({"FATAL": 0, "CRITICAL": 1, "MAJOR": 2, "MINOR": 3, "ADVISORY": 4}[RULES[r].severity], -len(br[r])))[:5]
    out.append("このExcelは人が見るための体裁になっていて、プログラムやAIがそのまま読むと誤読します。主な理由:")
    for rid in top:
        out.append(f"・{PLAIN.get(rid, RULES[rid].name)}({len(br[rid])}か所)")
    if fix_result is not None:
        kinds = Counter(c.rule for c in fix_result.changes)
        out.append("")
        out.append(f"kami fix で {len(fix_result.changes)} か所を自動で直しました(元のファイルはそのまま)。")
        for rid, n in kinds.most_common(6):
            out.append(f"・{RULES[rid].name}: {n}か所")
        if fix_result.warnings:
            out.append(f"人の確認が必要なものが {len(fix_result.warnings)} 件あります(changes.csv の「要確認」)。")
    if before_score and after_score:
        out.append("")
        out.append("点数(各レベル100点満点): " + " / ".join(
            f"レベル{lv} {'-' if before_score.levels[lv].score is None else before_score.levels[lv].score}→"
            f"{'-' if after_score.levels[lv].score is None else after_score.levels[lv].score}" for lv in (1, 2, 3)))
        if any(after_score.levels[lv].score is None and before_score.levels[lv].score is not None for lv in (1, 2, 3)):
            out.append("(「-」は、修正後に判定できる表が残っていないという意味です。点数が上がったとは言えません。)")
    if after is not None and after.issues:
        out.append("")
        out.append("修正後も残っている問題(機械では安全に直せないもの):")
        for rid, items in sorted(after.by_rule().items()):
            out.append(f"・{rid} {RULES[rid].name}: {items[0].message}")
    out.append("")
    out.append(f"根拠: {GYOUSEI['title']} {GYOUSEI['url']} / {SOUMU['title']} {SOUMU['url']}")
    return "\n".join(out)

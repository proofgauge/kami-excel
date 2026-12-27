"""Small, dependency-free text helpers (original implementation)."""
from __future__ import annotations

import re
import unicodedata
from dataclasses import dataclass
from datetime import date, datetime
from decimal import Decimal

# --------------------------------------------------------------- full-width
_ZEN_DIGITS = {0xFF10 + i: 0x30 + i for i in range(10)}
_ZEN_ALPHA = {0xFF21 + i: 0x41 + i for i in range(26)} | {0xFF41 + i: 0x61 + i for i in range(26)}
_ZEN_NUM_PUNCT = {ord("，"): ",", ord("．"): ".", ord("－"): "-", ord("＋"): "+", ord("％"): "%",
                  ord("／"): "/", ord("（"): "(", ord("）"): ")", ord("　"): " ", ord("："): ":"}


def zen_to_han_number_text(s: str) -> str:
    """Full-width digits, letters and number punctuation -> ASCII."""
    return s.translate(_ZEN_DIGITS).translate(_ZEN_ALPHA).translate(_ZEN_NUM_PUNCT)


def identifier_header(h: str) -> bool:
    """Do not infer membership or sequence numbers from adjacent records."""
    return bool(re.search(r"コード|番号|識別子|code|(?:No\.?|ID)(?:$|[ _(])", zen_to_han_number_text(h), re.I))


def has_zenkaku_digit(s: str) -> bool:
    return any(0xFF10 <= ord(ch) <= 0xFF19 for ch in s)


# ------------------------------------------------------ platform-dependent chars
# The rule text gives no character list; these Unicode blocks hold the classic
# NEC/IBM extension characters (丸数字, ローマ数字, ㈱, ㍻, ㎡ …).  kami's interpretation.
_PD_RANGES = [(0x2460, 0x24FF), (0x2160, 0x217F), (0x2776, 0x2793), (0x3200, 0x32FF), (0x3300, 0x33FF)]
_PD_SINGLE = {0x2116, 0x2121}  # № ℡


def is_platform_dependent(ch: str) -> bool:
    o = ord(ch)
    return o in _PD_SINGLE or any(a <= o <= b for a, b in _PD_RANGES)


def platform_chars(s: str) -> list[str]:
    return [ch for ch in s if is_platform_dependent(ch)]


def replace_platform_chars(s: str) -> str:
    """①→(1) (the guideline's own CSV example writes 収納済額(1)); others via NFKC (㈱→(株), ㍻→平成, ㎡→m2)."""
    out = []
    for ch in s:
        if not is_platform_dependent(ch):
            out.append(ch)
            continue
        o = ord(ch)
        if 0x2460 <= o <= 0x2473:
            out.append(f"({o - 0x2460 + 1})")
        elif 0x2776 <= o <= 0x277F:
            out.append(f"({o - 0x2776 + 1})")
        else:
            out.append(unicodedata.normalize("NFKC", ch))
    return "".join(out)


# --------------------------------------------------------------- whitespace
_WS = " \u3000\t"
_CJK = re.compile(r"[\u3040-\u30ff\u3400-\u9fff\uf900-\ufaff々〆ヶ]")


def is_cjk(ch: str) -> bool:
    return bool(_CJK.match(ch))


def spacing_problems(s: str) -> list[str]:
    """Return a list of problem kinds found in a text cell (empty list = fine)."""
    kinds = []
    if "\n" in s or "\r" in s:
        kinds.append("改行")
    one = s.replace("\r", "").replace("\n", "")
    if one != one.strip(_WS):
        kinds.append("前後の空白" if one.lstrip(_WS) == one or one.rstrip(_WS) == one else "前後の空白")
    core = one.strip(_WS)
    tokens = [t for t in re.split(r"[ \u3000\t]+", core) if t]
    if len(tokens) >= 2 and all(len(t) == 1 for t in tokens):
        kinds.append("均等割付の空白")
    elif re.search(r"[ \u3000\t]{2,}", core):
        kinds.append("連続した空白")
    elif re.search(r"(?<=[\u3040-\u30ff\u3400-\u9fff])[ \u3000](?=[\u3040-\u30ff\u3400-\u9fff])", core) and len(tokens) >= 2 \
            and (any(len(t) == 1 for t in tokens) or core[0] in "（(") and len(core) <= 10:
        # e.g. 「氏　名」「津 市」: a space inside a short label next to a single character
        kinds.append("均等割付の空白")
    return kinds


def fix_spacing(s: str) -> str:
    """Remove layout-only whitespace.  Keeps one space between multi-character tokens
    (e.g. person names 「山田 太郎」), joins character-spaced words (「伊 勢 市」→「伊勢市」,
    the guideline's own example) and joins line breaks (「鎮痛剤\\nA-1」→「鎮痛剤A-1」)."""
    lines = [ln.strip(_WS) for ln in re.split(r"\r\n|\r|\n", s)]
    joined = ""
    for ln in lines:
        if not ln:
            continue
        if joined and joined[-1].isascii() and joined[-1].isalnum() and ln[0].isascii() and ln[0].isalnum():
            joined += " "
        joined += ln
    tokens = [t for t in re.split(r"[ \u3000\t]+", joined) if t]
    if not tokens:
        return ""
    if len(tokens) >= 2 and all(len(t) == 1 for t in tokens):
        return "".join(tokens)
    if any(len(t) == 1 and is_cjk(t) for t in tokens) and len(joined) <= 8 and all(is_cjk(t[0]) for t in tokens):
        return "".join(tokens)
    if joined[0] in "（(" and len(joined) <= 10 and all(is_cjk(t[-1]) or is_cjk(t[0]) for t in tokens):
        return "".join(tokens)
    return " ".join(tokens)


# --------------------------------------------------------------- numbers
UNITS = [
    "百万円", "千万円", "十億円", "億円", "万円", "千円", "円", "千人", "万人", "人", "千世帯", "世帯", "千件", "件",
    "千台", "台", "千戸", "戸", "千本", "本", "冊", "校", "か所", "箇所", "ヶ所", "カ所", "社", "店", "頭", "羽",
    "歳", "才", "回", "時間", "日", "か月", "ヶ月", "kg", "t", "トン", "km2", "km", "ha", "m2", "㎡", "m", "%",
    "％", "ポイント", "pt", "倍", "人泊",
]
_UNIT_RE = "|".join(re.escape(u) for u in sorted(UNITS, key=len, reverse=True))
SPECIAL_SYMBOLS = {"-", "−", "―", "—", "‐", "…", "・・・", "...", "X", "x", "χ", "***", "**", "*", "…", "△0", "0.0"}
SPECIAL_ONLY = re.compile(r"^(?:-|−|―|—|‐|…|・{1,3}|\.{3}|X|x|χ|\*{1,3}|ー)$")
_FOOT = r"(?:※\s*\d*|\*\d+|\(注\s*\d*\)|注\s*\d+|[†‡])"
_NUM = r"(?:\d{1,3}(?:,\d{3})+|\d{1,3}(?: \d{3})+|\d+)(?:\.\d+)?"
_NUM_RE = re.compile(
    rf"^(?P<pre>)\s*(?P<sign>[▲△\-−‐―]?)\s*(?P<yen>[¥￥])?\s*(?P<num>{_NUM})\s*(?P<unit>{_UNIT_RE})?\s*(?P<foot>{_FOOT})?$"
)


@dataclass
class ParsedNumber:
    value: float | int
    unit: str = ""
    note: str = ""
    changed: bool = True  # the text differs from a plain ASCII number


def exact_excel_number(text: str) -> bool:
    """Keep identifiers, underflow and over-precision values as text."""
    if not re.fullmatch(r"[+-]?[0-9]+(?:\.[0-9]+)?", text):
        return False
    unsigned = text.lstrip("+-")
    integer = unsigned.partition(".")[0]
    if len(integer) > 1 and integer.startswith("0"):
        return False
    if len(integer) > 15 or len(unsigned) > 340:
        return False
    significant = unsigned.replace(".", "").lstrip("0").rstrip("0")
    if len(significant) > 15:
        return False
    number = Decimal(text)
    return not number or (number.adjusted() >= -307 and Decimal(str(float(number))) == number)


def _number_unit(m: re.Match) -> str:
    return m.group("unit") or ("円" if m.group("yen") else "")


def number_text_unit(s: str) -> str | None:
    """Recognize a numeric token without deciding whether Excel can store it.

    None means not a number, "" a number without a unit. Leading zeroes and
    precision belong to the original record even when conversion is unsafe.
    """
    m = _NUM_RE.match(zen_to_han_number_text(s).strip())
    return _number_unit(m) if m else None


def parse_number_text(s: str) -> ParsedNumber | None:
    """Parse a *string* that represents one number.  Returns None if it is not
    exactly one number (with optional sign ▲/△, thousands commas, unit, footnote)."""
    t = zen_to_han_number_text(s).strip()
    if not t:
        return None
    m = _NUM_RE.match(t)
    if not m:
        return None
    num = m.group("num").replace(",", "").replace(" ", "")
    if not exact_excel_number(num):
        return None
    val: float | int = float(num) if "." in num else int(num)
    if m.group("sign"):
        val = -val
    note = " ".join(x for x in (m.group("pre"), m.group("foot")) if x)
    return ParsedNumber(val, _number_unit(m), note)


def is_number_like(v) -> bool:
    if isinstance(v, bool):
        return False
    if isinstance(v, (int, float)):
        return True
    return isinstance(v, str) and parse_number_text(v) is not None


def numeric_tokens(s: str) -> list[str]:
    t = zen_to_han_number_text(s)
    return re.findall(r"\d{1,3}(?:,\d{3})+(?:\.\d+)?|\d+(?:\.\d+)?", t)


_ISO_DATE = re.compile(r"^(?:19|20)\d{2}[-/](?:0?[1-9]|1[0-2])(?:[-/](?:0?[1-9]|[12]\d|3[01]))?(?:[ T]\d{1,2}:\d{2}(?::\d{2})?)?$")


def is_date_like(v) -> bool:
    if hasattr(v, "year"):
        return True
    return isinstance(v, str) and bool(_ISO_DATE.match(zen_to_han_number_text(v).strip()))


def is_year_like(v) -> bool:
    if isinstance(v, bool):
        return False
    if isinstance(v, int) and 1900 <= v <= 2100:
        return True
    if isinstance(v, str):
        t = zen_to_han_number_text(v).strip()
        return bool(re.fullmatch(r"(19|20)\d{2}(年度?|年)?", t)) or wareki_to_seireki(t) is not None
    return False


# --------------------------------------------------------------- 和暦
ERAS = {"明治": 1868, "大正": 1912, "昭和": 1926, "平成": 1989, "令和": 2019,
        "M": 1868, "T": 1912, "S": 1926, "H": 1989, "R": 2019}
_ERA_FULL = r"(?P<era>明治|大正|昭和|平成|令和)\s*(?P<y>\d{1,2}|元)\s*年(?P<fy>度)?(?:\s*(?P<m>\d{1,2})\s*月(?:\s*(?P<d>\d{1,2})\s*日)?)?"
_ERA_ABBR = r"(?P<era>[MTSHR])\s*\.?\s*(?P<y>\d{1,2}|元)(?:(?P<fy>年度)|年)?(?:[./](?P<m>\d{1,2})(?:[./](?P<d>\d{1,2}))?)?"
_RE_FULL = re.compile(rf"^{_ERA_FULL}$")
_RE_ABBR = re.compile(rf"^{_ERA_ABBR}$", re.I)
_RE_ANY_WAREKI = re.compile(r"(明治|大正|昭和|平成|令和)\s*(\d{1,2}|元)\s*年|(?<![A-Za-z])[MTSHR]\s*\.?\s*\d{1,2}\s*(?:[./]\s*\d{1,2}|年)", re.I)
_RE_TWO_DIGIT_DATE = re.compile(r"^\d{2}[./]\d{1,2}[./]\d{1,2}$")


def contains_wareki(s: str) -> bool:
    return bool(_RE_ANY_WAREKI.search(zen_to_han_number_text(s)))


def is_two_digit_year_date(s: str) -> bool:
    return bool(_RE_TWO_DIGIT_DATE.match(zen_to_han_number_text(s).strip()))


def wareki_to_seireki(s: str) -> str | None:
    """Convert a cell that is *only* a 和暦 date/year to 西暦 text.
    令和5年→2023年, 平成30年度→2018年度, R5.4.1→2023-04-01, 令和元年5月→2019-05.
    Returns None if the text is not exactly a 和暦 expression."""
    t = zen_to_han_number_text(s).strip()
    m = _RE_FULL.match(t) or _RE_ABBR.match(t)
    if not m:
        return None
    era = m.group("era").upper() if len(m.group("era")) == 1 else m.group("era")
    y = 1 if m.group("y") == "元" else int(m.group("y"))
    year = ERAS[era] + y - 1
    mo, d = m.group("m"), m.group("d")
    if mo and d:
        try:
            return date(year, int(mo), int(d)).isoformat()
        except ValueError:
            return None
    if mo:
        if not 1 <= int(mo) <= 12:
            return None
        return f"{year:04d}-{int(mo):02d}"
    if m.group("fy"):
        return f"{year}年度"
    if _RE_ABBR.match(t) and not re.search(r"年", t) and len(m.group("era")) == 1 and "." not in t:
        return f"{year}年"
    return f"{year}年"


def to_iso_if_date(v):
    if isinstance(v, datetime):
        return v.date().isoformat() if (v.hour, v.minute, v.second) == (0, 0, 0) else v.isoformat(sep=" ")
    if isinstance(v, date):
        return v.isoformat()
    return v


_TIME_HEADER = re.compile(r"^(?P<t>(?:19|20)\d{2}(?:年度|年)?(?:\d{1,2}月)?)(?:[_\s](?P<rest>.*))?$")
_TIME_HEADER_TAIL = re.compile(r"^(?P<rest>.*?)[_\s](?P<t>(?:19|20)\d{2}(?:年度|年)?(?:\d{1,2}月)?)$")


def split_time_header(h: str):
    """'2021年度_男' -> ('2021年度', '男'); '人口_2021年' -> ('2021年', '人口'); else None."""
    h = h.strip()
    m = _TIME_HEADER.match(h)
    if m:
        return m.group("t"), (m.group("rest") or "")
    m = _TIME_HEADER_TAIL.match(h)
    if m:
        return m.group("t"), m.group("rest")
    return None


@dataclass
class WideColumns:
    """A one-to-one mapping from (period, measure) to an input column."""
    columns: list[int]
    source: dict[tuple[str, str], int]
    units: dict[str, str]
    conflict: str = ""


def wide_columns(headers: list[str]) -> WideColumns:
    """Plan a pivot without guessing which measurement or unit a value belongs to."""
    plan = WideColumns([], {}, {})
    for j, header in enumerate(headers):
        suffix = re.search(r"\(([^()]*)\)$", header)
        pair = split_time_header(header[:suffix.start()] if suffix else header)
        if pair is None:
            continue
        plan.columns.append(j)
        period, measure = pair
        unit = suffix.group(0) if suffix else ""
        if plan.conflict:
            continue
        if pair in plan.source:
            other = headers[plan.source[pair]]
            plan.conflict = f"「{other}」と「{header}」の時点・項目が重複しています"
        elif measure in plan.units and plan.units[measure] != unit:
            first = plan.units[measure] or "単位なし"
            plan.conflict = f"「{measure or '値'}」の単位が揃っていません（{first}、{unit or '単位なし'}）"
        else:
            plan.source[pair] = j
            plan.units[measure] = unit
    return plan


# --------------------------------------------------------------- 都道府県 (JIS X 0401 codes)
PREFECTURES = [
    "北海道", "青森県", "岩手県", "宮城県", "秋田県", "山形県", "福島県", "茨城県", "栃木県", "群馬県", "埼玉県",
    "千葉県", "東京都", "神奈川県", "新潟県", "富山県", "石川県", "福井県", "山梨県", "長野県", "岐阜県", "静岡県",
    "愛知県", "三重県", "滋賀県", "京都府", "大阪府", "兵庫県", "奈良県", "和歌山県", "鳥取県", "島根県", "岡山県",
    "広島県", "山口県", "徳島県", "香川県", "愛媛県", "高知県", "福岡県", "佐賀県", "長崎県", "熊本県", "大分県",
    "宮崎県", "鹿児島県", "沖縄県",
]
PREF_CODE = {name: f"{i + 1:02d}" for i, name in enumerate(PREFECTURES)}
PREF_SHORT = {(n if n == "北海道" else n[:-1]): n for n in PREFECTURES}


def prefecture_official(s: str) -> str | None:
    t = s.strip().replace(" ", "").replace("\u3000", "")
    if t in PREF_CODE:
        return t
    return PREF_SHORT.get(t)


_PAREN_YEAR = re.compile(r"[(（]\s*((?:19|20)\d{2})\s*[)）]")


def paren_seireki(v) -> str | None:
    """'平成12年（2000）' / '17 （2005）' -> '2000' / '2005' (the 西暦 already written in brackets)."""
    if not isinstance(v, str):
        return None
    t = zen_to_han_number_text(v)
    m = _PAREN_YEAR.search(t)
    if not m:
        return None
    rest = _PAREN_YEAR.sub("", t)
    rest = re.sub(r"(明治|大正|昭和|平成|令和|[MTSHR])|[年度\s.]|\d", "", rest)
    return m.group(1) if rest == "" else None

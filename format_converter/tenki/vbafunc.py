"""VBA の組み込み関数のうち、結果を左右するものを日本語環境の挙動で再現する。

ここで再現しているもの(実出力で確かめたものに ✔):
- Trim ✔ 半角・全角スペースを両端から削る(11-3-1 の実出力と一致)
- IsNumeric 全角数字・桁区切り・前後空白を数値と見る
- IsDate / CDate 「年」を含まない日付表記(yyyy/m/d・yyyy-m-d・m/d)
- NormalizeForMatch(VBA 側の自作関数)
"""
from __future__ import annotations

import datetime
import re

_Z2H = str.maketrans("０１２３４５６７８９＋－．，", "0123456789+-.,")

# NormalizeForMatch が消す空白系コードポイント
_SPACE_CODES = frozenset({32, 12288, 160, 8239, 8288, 65279, 9} | set(range(8192, 8203)))


def normalize_for_match(s: str) -> str:
    """NormalizeForMatch: 空白系の文字だけを1文字ずつ除く(それ以外は変えない)。"""
    return "".join(ch for ch in s if ord(ch) not in _SPACE_CODES)


def trim(s: str) -> str:
    """VBA Trim(日本語環境): 両端の半角・全角スペースを削る。"""
    return s.strip(" 　")


def zen_digits_to_han(s: str) -> str:
    """全角数字 → 半角(VBA の Chr(Asc("0") + AscW(ch) - AscW("０")) と同じ)。"""
    return "".join(chr(ord(ch) - 0xFF10 + 0x30) if "０" <= ch <= "９" else ch for ch in s)


_NUM = re.compile(r"[+-]?(\d+\.?\d*|\.\d+)([eE][+-]?\d+)?")


def is_numeric(s: str) -> bool:
    """IsNumeric(文字列)。空文字は False。"""
    t = trim(s).translate(_Z2H).replace(",", "")
    return bool(t) and bool(_NUM.fullmatch(t))


def to_number(s: str) -> float:
    return float(trim(s).translate(_Z2H).replace(",", ""))


def _parse_date(s: str, today: datetime.date | None = None) -> datetime.date | None:
    t = trim(s).translate(_Z2H)
    m = re.fullmatch(r"(\d{4})[/-](\d{1,2})[/-](\d{1,2})(?:\s+\d{1,2}:\d{2}(?::\d{2})?)?", t)
    if m:
        y, mo, d = map(int, m.groups())
    else:
        m = re.fullmatch(r"(\d{1,2})/(\d{1,2})", t)
        if not m:
            return None
        y = (today or datetime.date.today()).year
        mo, d = map(int, m.groups())
    try:
        return datetime.date(y, mo, d)
    except ValueError:
        return None


def is_date(s: str) -> bool:
    """IsDate(文字列)。"年" を含む表記は呼び出し側で避けている(ConvertToSeireki)。"""
    return _parse_date(s) is not None


def cdate_ymd(s: str, today: datetime.date | None = None) -> datetime.date:
    d = _parse_date(s, today)
    if d is None:
        raise ValueError(f"CDate できない: {s!r}")
    return d

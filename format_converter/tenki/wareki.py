"""和暦/混在形式の日付 → 西暦「yyyy年m月d日」(ConvertToSeireki)。"""
from __future__ import annotations

import datetime
from typing import Optional

from .vbafunc import cdate_ymd, is_date, is_numeric, normalize_for_match, to_number, zen_digits_to_han

_ERAS = (("平成", 1988), ("令和", 2018), ("昭和", 1925))
_ERA_LETTERS = (("H", 1988), ("R", 2018), ("S", 1925))


def convert_to_seireki(value: str, today: Optional[datetime.date] = None) -> tuple[str, str]:
    """戻り値は (変換結果, メモ)。変換できなければ元の文字列をそのまま返す。

    VBA のコードどおり:
    - 「年」を含まず IsDate が真 → CDate して yyyy年m月d日
    - 平成/令和/昭和・H/R/S(大小文字)・4桁西暦・年号なし(1〜3桁 → すべて平成と推定)
    - 「日」が無ければ 1日。年 1900〜2100・月 1〜12・日 1〜31 の外は元のまま。暦の妥当性は見ない
    - 出力は空白もゼロ埋めもしない(例「H19年 9月 18日」→「2007年9月18日」)
    """
    if "年" not in value and is_date(value):
        d = cdate_ymd(value, today)
        return f"{d.year}年{d.month}月{d.day}日", "IsDate"
    norm = normalize_for_match(value)
    if not norm:
        return value, ""
    norm = zen_digits_to_han(norm)
    py, pm, pd = norm.find("年"), norm.find("月"), norm.find("日")
    if py < 0 or pm < 0 or pm < py:
        return value, ""
    head = norm[:py]
    note = ""
    base: Optional[int] = None
    year_text = ""
    for name, b in _ERAS:
        if head[:2] == name:
            base, year_text = b, head[2:]
            break
    else:
        for letter, b in _ERA_LETTERS:
            if head[:1].upper() == letter:
                base, year_text = b, head[1:]
                break
        else:
            if is_numeric(head):
                if len(head) == 4:
                    base, year_text = 0, head
                else:
                    base, year_text = 1988, head
                    note = f"年号なし{head}年 -> 平成と推定"
            else:
                return value, ""
    if not is_numeric(year_text):
        return value, ""
    yy = _clng(year_text) + base
    month_text = norm[py + 1:pm]
    if not is_numeric(month_text):
        return value, ""
    mm = _clng(month_text)
    if pd > pm:
        day_text = norm[pm + 1:pd]
        if not is_numeric(day_text):
            return value, ""
        dd = _clng(day_text)
    else:
        dd = 1
    if yy < 1900 or yy > 2100 or not 1 <= mm <= 12 or not 1 <= dd <= 31:
        return value, ""
    return f"{yy}年{mm}月{dd}日", note


def _clng(s: str) -> int:
    """CLng: 小数は銀行丸め(Python の round と同じ)。"""
    return int(round(to_number(s)))

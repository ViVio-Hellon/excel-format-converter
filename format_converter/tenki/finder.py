"""見出しを探し、隣の値を取る(FindKeywordNormalized / GetAdjacentValue / IsLabelLikeText /
IsBlankDatePlaceholder)。"""
from __future__ import annotations

from typing import Optional

from . import rules
from .model import Sheet
from .vbafunc import normalize_for_match, trim, zen_digits_to_han


def find_keyword(sh: Sheet, area: tuple[int, int, int, int], keys: str) -> Optional[tuple[int, int]]:
    """FindKeywordNormalized。

    範囲を行優先で見て、正規化したセル値にキーワード(|区切り)のどれかが含まれれば単セル一致。
    単セル一致しなかったセルは、右に空でないセルが続く限り最大5セルを連結して部分一致を見る。
    単セル一致が1件でもあればそれを、無ければ連結一致を使う。複数あれば最も左の列
    (同じ列なら先に見つかった上の行)。
    """
    r1, c1, r2, c2 = min(area[0], area[2]), min(area[1], area[3]), max(area[0], area[2]), max(area[1], area[3])
    norm_keys = [normalize_for_match(k) for k in keys.split("|")]
    best_single: Optional[tuple[int, int]] = None
    best_join: Optional[tuple[int, int]] = None
    for r in range(r1, r2 + 1):
        for c in range(c1, c2 + 1):
            if sh.is_empty(r, c):
                continue
            cell_norm = normalize_for_match(sh.text(r, c))
            if any(k and k in cell_norm for k in norm_keys):
                if best_single is None or c < best_single[1]:
                    best_single = (r, c)
                continue
            joined = cell_norm
            for n in range(1, rules.PAIR_SPAN + 1):
                if sh.is_empty(r, c + n):
                    break
                joined += normalize_for_match(sh.text(r, c + n))
            if any(k and k in joined for k in norm_keys):
                if best_join is None or c < best_join[1]:
                    best_join = (r, c)
    return best_single if best_single is not None else best_join


def _label_keys() -> list[str]:
    allk = "|".join(h[1] for h in rules.HEADER_ITEMS)
    allk += "|" + "|".join(b[1] for b in rules.DETAIL_BLOCKS)
    allk += "|" + rules.EXTRA_LABEL_KEYWORDS
    return [normalize_for_match(k) for k in allk.split("|")]


_LABEL_KEYS = _label_keys()


def is_label_like(s: str) -> bool:
    """IsLabelLikeText: 正規化した値が、2文字以上のラベル語のどれかで始まるか。"""
    n = normalize_for_match(s)
    if not n:
        return False
    return any(len(k) >= 2 and n.startswith(k) for k in _LABEL_KEYS)


def is_blank_date_placeholder(s: str) -> bool:
    """IsBlankDatePlaceholder: 「年」と「日」を含み、数字(半角・全角)を1つも含まない。"""
    n = normalize_for_match(s)
    if not n or "年" not in n or "日" not in n:
        return False
    return not any(ch.isdigit() for ch in zen_digits_to_han(n) if ch.isascii())


def adjacent_value(sh: Sheet, hit: tuple[int, int], keys: str) -> tuple[str, str]:
    """GetAdjacentValue。戻り値は (値, どこから取ったか)。値が無ければ ("", "なし")。

    優先順: 右隣 → 真下 → 同一セル切出 → 右下。基準はヒットセルの結合範囲。
    右下だけは空文字でも採用する(VBA のとおり。結果は "")。
    """
    r, c = hit
    a = sh.merge_area(r, c)

    def at(rr: int, cc: int) -> str:
        tr, tc = sh.top_left(rr, cc)
        return trim(sh.text(tr, tc))

    cand = at(a[0], a[3] + 1)
    if cand and not is_label_like(cand) and not is_blank_date_placeholder(cand):
        return cand, "右隣"
    cand = at(a[2] + 1, a[1])
    if cand and not is_label_like(cand) and not is_blank_date_placeholder(cand):
        return cand, "真下"
    self_text = trim(sh.text(r, c))
    for key in keys.split("|"):
        pos = self_text.find(key)
        if pos >= 0:
            work = self_text[pos + len(key):]
            while work and work[0] in ":： 　":
                work = work[1:]
            work = trim(work)
            if work and not is_blank_date_placeholder(work):
                return work, "同一セル"
            break
    cand = at(a[2] + 1, a[3] + 1)
    if not is_label_like(cand) and not is_blank_date_placeholder(cand):
        return cand, "右下"
    return "", "なし"

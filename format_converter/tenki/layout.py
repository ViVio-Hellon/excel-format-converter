"""旧書式シートの読み解き: 対象ページの選別と順序、明細ブロックの列範囲、NO 行、
AB 分担、セルの連結(GetOldPageSheets / GetPageNumberFromSheet / DetectBlockRanges /
FixColumnShiftForAllBlocks / ScanDetailRows / GetActualLastRow / DetectAbHeaders /
JoinCellsText / JoinCellsTextStrict)。"""
from __future__ import annotations

from dataclasses import dataclass
from typing import Optional

from . import rules
from .finder import find_keyword
from .model import Book, Sheet
from .vbafunc import is_date, is_numeric, normalize_for_match, to_number, trim, zen_digits_to_han


# ---------------------------------------------------------------- ページ
@dataclass
class PageSheet:
    sheet: Sheet
    page_no: int
    how: str


def page_number_from_sheet(sh: Sheet, fallback: int) -> tuple[int, str]:
    """GetPageNumberFromSheet:「全○ページ中△ページ」の△。無ければブック内の順番。"""
    if not sh.cells:
        return fallback, "表記なし"
    hit = find_keyword(sh, sh.used, "ページ中")
    if hit is None:
        return fallback, "表記なし"
    text = normalize_for_match(sh.text(*hit))
    pos = text.find("ページ中")
    if pos < 0:
        return fallback, f"「{sh.text(*hit)}」は連結一致のみ"
    num = ""
    for ch in text[pos + len("ページ中"):]:
        if "0" <= ch <= "9" or "０" <= ch <= "９":
            num += zen_digits_to_han(ch)
        elif num:
            break
    if num and is_numeric(num):
        return int(num), f"「{sh.text(*hit)}」"
    return fallback, f"「{sh.text(*hit)}」に番号なし"


def select_page_sheets(book: Book) -> list[PageSheet]:
    """GetOldPageSheets: 可視・除外名(一致または前方一致)以外のシートを、ページ番号の昇順に。

    並べ替えは VBA と同じ単純選択ソート(同じ番号の並びも VBA と同じになる)。
    """
    excludes = [e for e in rules.OLD_SHEET_EXCLUDE.split("|") if e]
    pages: list[PageSheet] = []
    for sh in book.sheets:
        if not sh.visible:
            continue
        if any(sh.name == e or sh.name.startswith(e) for e in excludes):
            continue
        if rules.OLD_SHEET_PREFIX and not sh.name.startswith(rules.OLD_SHEET_PREFIX):
            continue
        no, how = page_number_from_sheet(sh, len(pages) + 1)
        pages.append(PageSheet(sh, no, how))
    n = len(pages)
    for i in range(n - 1):
        for j in range(i + 1, n):
            if pages[j].page_no < pages[i].page_no:
                pages[i], pages[j] = pages[j], pages[i]
    return pages


# ---------------------------------------------------------------- 明細ブロックの列
@dataclass
class BlockRange:
    name: str
    has_photo: bool
    found: bool = False
    col_from: int = 0
    col_to: int = 0
    hit: Optional[tuple[int, int]] = None


def detect_block_ranges(sh: Sheet, debug: list[str]) -> list[BlockRange]:
    """DetectBlockRanges(+ FixColumnShiftForAllBlocks)。"""
    ranges: list[BlockRange] = []
    for name, keys, photo, _col in rules.DETAIL_BLOCKS:
        hit = find_keyword(sh, rules.SEARCH_RANGE, keys)
        br = BlockRange(name, photo)
        if hit is not None:
            br.found, br.col_from, br.hit = True, hit[1], hit
        ranges.append(br)
    n = len(ranges)
    for i in range(n - 1):                     # 列の昇順(未検出は末尾)
        for j in range(i + 1, n):
            if ranges[j].found and ranges[i].found:
                if ranges[j].col_from < ranges[i].col_from:
                    ranges[i], ranges[j] = ranges[j], ranges[i]
            elif ranges[j].found and not ranges[i].found:
                ranges[i], ranges[j] = ranges[j], ranges[i]
    for i in range(n):
        x = ranges[i]
        if not x.found:
            continue
        if i < n - 1 and ranges[i + 1].found:
            nxt = ranges[i + 1].col_from
            x.col_to = nxt - 1 if nxt > x.col_from else x.col_from
        else:
            x.col_to = sh.used_last_col
    debug.append(f"[列検出] シート[{sh.name}]")
    for x in ranges:
        debug.append(f"  {x.name} : 列{x.col_from}-{x.col_to}" if x.found else f"  {x.name} : 見出し未検出")
    fix_column_shift(ranges, sh, debug)
    return ranges


def _filled(sh: Sheet, r: int, c: int) -> bool:
    return not sh.is_empty(r, c) and trim(sh.text(r, c)) != ""


def fix_column_shift(ranges: list[BlockRange], sh: Sheet, debug: list[str]) -> None:
    """FixColumnShiftForAllBlocks: 見出し列より1列手前の方がデータが2倍以上多ければ、範囲を手前へ広げる。

    数えるのは 1行目〜UsedRange の最終行(見出し行も含む)。手前列が別ブロックの終端なら
    そのブロックから1列譲り受ける。
    """
    last = sh.used_last_row
    for i, x in enumerate(ranges):
        if not (x.found and x.col_from > 1):
            continue
        ch, cp = x.col_from, x.col_from - 1
        cnt_h = sum(1 for r in range(1, last + 1) if _filled(sh, r, ch))
        cnt_p = sum(1 for r in range(1, last + 1) if _filled(sh, r, cp))
        if not (cnt_p > 0 and cnt_p >= cnt_h * rules.COLUMN_SHIFT_RATIO):
            continue
        conflict = next((j for j, y in enumerate(ranges) if j != i and y.found and y.col_to == cp), -1)
        if conflict >= 0:
            ranges[conflict].col_to -= 1
            debug.append(f"  [列ズレ補正] {x.name} : 見出し列={ch}(データ{cnt_h}行) より手前列={cp}"
                         f"(データ{cnt_p}行)が濃厚のため、{ranges[conflict].name}から1列譲り受け")
            x.col_from = cp
        elif i == 0 or not any(j != i and y.found and y.col_from <= cp <= y.col_to for j, y in enumerate(ranges)):
            debug.append(f"  [列ズレ補正] {x.name} : 見出し列={ch}(データ{cnt_h}行) より手前列={cp}"
                         f"(データ{cnt_p}行)が濃厚のため範囲を拡張")
            x.col_from = cp


# ---------------------------------------------------------------- NO 行
def actual_last_row(sh: Sheet) -> int:
    """GetActualLastRow: A〜Z 列それぞれの End(xlUp) の最大。"""
    last = max(sh.column_last_row(c) for c in range(1, 27))
    return last if last >= 1 else 100


def _positive_integer(sh: Sheet, r: int, c: int) -> bool:
    """IsNumeric(c.Value) And c.Value > 0 And c.Value = Int(c.Value)。"""
    cell = sh.cell(r, c)
    if cell.kind == "n":
        v = to_number(cell.text)
    elif cell.kind == "s" and is_numeric(cell.text):
        v = to_number(cell.text)
    else:            # 空(IsNumeric は True だが 0)・日付・真偽(True=-1)
        return False
    return v > 0 and v == int(v)


def no_rows(sh: Sheet, last_row: int) -> list[int]:
    """A1:B(lastRow) を行優先で見て、正の整数のセルの行番号を並べる(A・B 両方なら2回入る)。"""
    rows = []
    for r in range(1, last_row + 1):
        for c in (1, 2):
            if _positive_integer(sh, r, c):
                rows.append(r)
    return rows


# ---------------------------------------------------------------- AB 分担
@dataclass(frozen=True)
class AbHeaders:
    col_a: int
    name_a: str
    col_b: int
    name_b: str
    row: int


def detect_ab_headers(sh: Sheet, col_from: int, col_to: int, first_detail_row: int,
                      debug: list[str]) -> Optional[AbHeaders]:
    """DetectAbHeaders: 作業手順の見出しの直下1行に、担当名らしい文字列が2つ以上あれば AB 分担。"""
    hit = find_keyword(sh, (1, col_from, first_detail_row - 1, col_to), "作業手順")
    if hit is None:
        return None
    row = hit[0] + 1
    if row >= first_detail_row:
        return None
    lo, hi = rules.AB_NAME_LEN
    cands = []
    for c in range(col_from, col_to + 1):
        s = trim(sh.text(r=row, c=c))
        if lo <= len(s) <= hi and not is_numeric(s) and not is_date(s):
            if ("|" + normalize_for_match(s) + "|") not in rules.AB_EXCLUDE:
                cands.append((c, s))
    if len(cands) >= 2 and cands[1][0] > cands[0][0]:
        ab = AbHeaders(cands[0][0], cands[0][1], cands[1][0], cands[1][1], row)
        debug.append(f"      担当見出し発見(行{row}) : [{ab.name_a}] / [{ab.name_b}]")
        return ab
    return None


# ---------------------------------------------------------------- 連結
def join_cells(sh: Sheet, area: tuple[int, int, int, int], strict: bool = False) -> str:
    """JoinCellsText(strict=False) / JoinCellsTextStrict(strict=True)。

    範囲内の空でないセルを行優先に LF でつなぐ。結合セルは左上で1回だけ数え、
    通常は「左上が範囲内」、strict は「結合範囲全体が範囲内」のときだけ採る。
    範囲の角が逆でも Excel の Range と同じく正規化する。
    """
    r1, r2 = sorted((area[0], area[2]))
    c1, c2 = sorted((area[1], area[3]))
    out: list[str] = []
    seen: set[tuple[int, int]] = set()
    for r in range(r1, r2 + 1):
        for c in range(c1, c2 + 1):
            if sh.is_merged(r, c):
                a = sh.merge_area(r, c)
                if strict:
                    inside = a[0] >= r1 and a[2] <= r2 and a[1] >= c1 and a[3] <= c2
                else:
                    inside = r1 <= a[0] <= r2 and c1 <= a[1] <= c2
                if inside and (a[0], a[1]) not in seen:
                    seen.add((a[0], a[1]))
                    s = trim(sh.text(a[0], a[1]))
                    if s:
                        out.append(s)
            elif not sh.is_empty(r, c):
                s = trim(sh.text(r, c))
                if s:
                    out.append(s)
    return "\n".join(out)

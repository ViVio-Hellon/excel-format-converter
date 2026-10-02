"""配置計画を作る(Main_Transfer / CreateOutputSheet / EnsureSpace / ForceAddPage /
ScanAndPlace / PlaceHeaderText / ScanDetailRows / PlaceDetailRow / PlaceWorkStepsAB /
CopyShapesKeepLayout / ValidateTemplate)。

計画(`Plan.ops`)は、Excel ブリッジが原紙のコピーに対して上から順に行う操作の列:

    {"op": "start", "delete_from_row": 30, "clear": [11, 27]}
    {"op": "add_page", "page": 2, "top": 30, "clear": [33, 51], "force": false}
    {"op": "write", "cell": "C11", "value": "...", "font": {"name": "Meiryo UI", "bold": false, "color": "000000"}}
    {"op": "unmerge", "range": "C11:E11"} / {"op": "merge", "range": "C11:D11"}
    {"op": "shape", "ref": 0, "sheet": "作業標準１", "index": 3, "name": "図 3", "photo": true,
     "page_row": 1, "top": 12.5, "left": 30.0, "type_name": "画像", "log_page": 1}
    {"op": "print_area", "range": "$B$1:$Q$52"}          (D2 の直し)
    {"op": "page_number", "cell": "M30", "value": "全            2ページ中2"}   (D2 の直し)

font の bold / color が null のときは「変えない」(VBA で Font.Bold / Font.Color が Null)。
"""
from __future__ import annotations

import datetime
from dataclasses import dataclass, field
from typing import Any, Optional

from . import rules
from .finder import adjacent_value, find_keyword
from .layout import (BlockRange, actual_last_row, detect_ab_headers, detect_block_ranges, join_cells,
                     no_rows, select_page_sheets)
from .logbook import LogBook
from .model import Book, Sheet
from .rules import Options
from .vbafunc import normalize_for_match, to_number
from .wareki import convert_to_seireki

PAGE_NUMBER_FORMAT = "全            {total}ページ中{page}"   # 原紙 M30 の書き方に合わせる


class TransferError(Exception):
    """転記を始められない(VBA が MsgBox を出して中断する場面)。"""


def col_letter(c: int) -> str:
    s = ""
    while c:
        c, rem = divmod(c - 1, 26)
        s = chr(65 + rem) + s
    return s


def a1(r: int, c: int) -> str:
    return f"{col_letter(c)}{r}"


def range_address(r1: int, c1: int, r2: int, c2: int) -> str:
    """Range.Address(False, False)。1セルなら "B6"、それ以外は "B6:E7"。"""
    r1, r2 = sorted((r1, r2))
    c1, c2 = sorted((c1, c2))
    return a1(r1, c1) if (r1, c1) == (r2, c2) else f"{a1(r1, c1)}:{a1(r2, c2)}"


def page_start_row(p: int) -> int:
    """GetNewPageStartRow。"""
    return 1 if p <= 1 else rules.TPL_P1_ROWS + (p - 2) * rules.TPL_P2_ROWS + 1


def page_last_row(p: int) -> int:
    return rules.TPL_P1_ROW_TO if p <= 1 else page_start_row(p) + rules.TPL_P2_ROWS - 1


def source_font(sh: Sheet, r: int, c: int) -> dict[str, Any]:
    """ApplySourceFont: Meiryo UI 固定。太字・色は転記元(結合なら左上)から。Null は変えない。"""
    tr, tc = sh.top_left(r, c)
    cell = sh.cell(tr, tc)
    return {"name": rules.FONT_NAME, "bold": cell.bold, "color": cell.color}


def validate_template(tpl: Sheet) -> list[str]:
    """ValidateTemplate。欠けているラベルの説明を返す(空なら正常)。"""
    problems = []
    for addr, expected in rules.TEMPLATE_LABELS:
        col = 0
        letters = "".join(ch for ch in addr if ch.isalpha())
        for ch in letters:
            col = col * 26 + ord(ch) - 64
        row = int("".join(ch for ch in addr if ch.isdigit()))
        actual = normalize_for_match(tpl.text(row, col))
        if normalize_for_match(expected) not in actual:
            problems.append(f"{addr} に[{expected}]が見つかりません(実際=[{actual}])")
    return problems


SHAPE_TYPE_NAMES = {rules.MSO_PICTURE: "画像", rules.MSO_LINKED_PICTURE: "画像", rules.MSO_AUTOSHAPE: "オートシェイプ",
                    rules.MSO_FREEFORM: "フリーフォーム", rules.MSO_GROUP: "グループ",
                    rules.MSO_TEXTBOX: "テキストボックス", rules.MSO_LINE: "線"}


def shape_type_name(t: int) -> str:
    return SHAPE_TYPE_NAMES.get(t, f"図形(種別{t})")


@dataclass
class Plan:
    options: Options
    pages: list[dict[str, Any]] = field(default_factory=list)   # 旧書式の対象ページ(順序・根拠)
    ops: list[dict[str, Any]] = field(default_factory=list)
    log: LogBook = field(default_factory=LogBook)
    debug: list[str] = field(default_factory=list)
    new_pages: int = 1
    header: list[dict[str, Any]] = field(default_factory=list)   # 画面に出すヘッダーの結果
    details: list[dict[str, Any]] = field(default_factory=list)  # 画面に出す明細の結果

    def writes(self) -> dict[str, Any]:
        """最後に残るセルの値(セル番地 → 値)。結合の左上で上書きされた順を反映。"""
        out: dict[str, Any] = {}
        for op in self.ops:
            if op["op"] == "write":
                out[op["cell"]] = op["value"]
        return out

    def to_dict(self) -> dict[str, Any]:
        return {"pages": self.pages, "new_pages": self.new_pages, "ops": self.ops,
                "log": [e.__dict__ for e in self.log.events], "keep_system_log": self.log.keep_system_rows}


class _Placer:
    def __init__(self, options: Options, today: Optional[datetime.date]):
        self.opt = options
        self.today = today
        self.plan = Plan(options=options, log=LogBook(keep_system_rows=options.keep_system_log))
        self.page = 1
        self.cur = rules.DATA_START_ROW_P1
        self.end = rules.DATA_END_ROW_P1
        self.shape_ref = 0

    def _log(self, page: int, name: str, result: str, position: str = "", placed_row: int = 0,
             shape_ref: Optional[int] = None) -> None:
        """WriteLog。ログの出来事を控え、同じ順番で Excel 側でも書けるよう操作の列にも入れる。"""
        self.plan.log.write(page, name, result, position, placed_row, shape_ref)
        self.plan.ops.append({"op": "log", "page": page, "name": name, "result": result,
                              "position": position, "placed_row": placed_row, "shape_ref": shape_ref})

    # ---------------- 出力シート
    def start(self) -> None:
        self.plan.ops.append({"op": "start", "delete_from_row": rules.TPL_P1_ROWS + 1,
                              "clear": [self.cur, self.end] if rules.CLEAR_TEMPLATE_DATA else None})

    def _add_page(self, force: bool) -> None:
        top = page_start_row(self.page + 1)
        self.page += 1
        self.cur = top + rules.DATA_START_ROW_P2 - 1
        self.end = top + rules.DATA_END_ROW_P2 - 1
        self.plan.ops.append({"op": "add_page", "page": self.page, "top": top, "force": force,
                              "clear": [self.cur, self.end] if rules.CLEAR_TEMPLATE_DATA else None})
        if force:
            self.plan.debug.append(f"[ページ追加(図形用)] {self.page}枚目")
        else:
            self.plan.debug.append(f"[ページ追加] {self.page}枚目 : 貼付先={top} / 新カーソル={self.cur}"
                                   f" / 新データ終端={self.end}")
            self._log(0, "(システム)", f"{self.page}枚目を自動追加", "", self.cur)

    def ensure_space(self, rows_needed: int = 1) -> None:
        if self.cur + rows_needed - 1 <= self.end:
            return
        self._add_page(force=False)

    def write(self, cell: str, value: Any, font: Optional[dict[str, Any]]) -> None:
        self.plan.ops.append({"op": "write", "cell": cell, "value": value, "font": font})

    # ---------------- 1シート
    def scan_and_place(self, sh: Sheet, old_p: int) -> None:
        if self.opt.do_text:
            if old_p == 1:
                for item in rules.HEADER_ITEMS:
                    self.place_header(sh, item, old_p)
            self.scan_detail_rows(sh, old_p)
        if self.opt.do_photo or self.opt.do_shape:
            self.copy_shapes(sh, old_p)

    def place_header(self, sh: Sheet, item: tuple[str, str, str], old_p: int) -> None:
        name, keys, dest = item
        if not dest:
            return
        hit = find_keyword(sh, rules.SEARCH_RANGE, keys)
        if hit is None:
            self.plan.debug.append(f"[ヘッダー] {name} : 旧書式で未検出のためスキップ")
            self._log(old_p, name, "未検出のためスキップ", "", 0)
            self.plan.header.append({"item": name, "dest": dest, "result": "未検出のためスキップ"})
            return
        value, where = adjacent_value(sh, hit, keys)
        pos = f"{sh.name}!{a1(*hit)}"
        if value == "":
            self.plan.debug.append(f"[ヘッダー] {name} : キーワードは有るがデータ空欄")
            self._log(old_p, name, "キーワードは有るがデータ空欄", pos, 0)
            self.plan.header.append({"item": name, "dest": dest, "found": pos, "result": "キーワードは有るがデータ空欄"})
            return
        raw = value
        if name in ("制定", "改定"):
            value, note = convert_to_seireki(value, self.today)
            if value != raw:
                self.plan.debug.append(f"[西暦変換] {name} : [{raw}] -> [{value}]")
            if note.startswith("年号なし"):
                self.plan.debug.append(f"[西暦変換/推定] {note} : [{raw}] -> {value}")
        self.write(dest, value, source_font(sh, *hit))
        dest_row = int("".join(ch for ch in dest if ch.isdigit()))
        self.plan.debug.append(f"[ヘッダー転記OK] {name} : 値=[{value}] -> {dest}")
        self._log(old_p, name, "転記成功", pos, dest_row)
        self.plan.header.append({"item": name, "dest": dest, "found": pos, "how": where, "raw": raw,
                                 "value": value, "result": "転記成功"})

    def scan_detail_rows(self, sh: Sheet, old_p: int) -> None:
        ranges = detect_block_ranges(sh, self.plan.debug)
        last = actual_last_row(sh)
        nos = no_rows(sh, last)
        self.plan.debug.append(f"[NO列検出] シート[{sh.name}] 明細件数={len(nos)}")
        if not nos:
            self._log(old_p, "(明細)", "NO列が検出できず明細スキャンをスキップ", sh.name, 0)
            return
        ab = None
        for x in ranges:
            if x.name == "作業手順" and x.found:
                ab = detect_ab_headers(sh, x.col_from, x.col_to, nos[0], self.plan.debug)
                break
        self.plan.debug.append(f"[AB分担判定(シート単位)] {sh.name} : {ab is not None}")
        for i, row_from in enumerate(nos):
            if i < len(nos) - 1:
                row_to = nos[i + 1] - 1
            else:
                row_to = min(row_from + rules.MAX_TRAILING_ROWS - 1, last)
            if row_to < row_from:
                row_to = row_from
            self.place_detail_row(sh, ranges, row_from, row_to, old_p, ab)

    def place_detail_row(self, sh: Sheet, ranges: list[BlockRange], row_from: int, row_to: int,
                         old_p: int, ab) -> None:
        dest_cols = {b[0]: b[3] for b in rules.DETAIL_BLOCKS}
        self.ensure_space(1)
        detail_row = self.cur
        wrote = False
        values: dict[str, str] = {}
        for x in ranges:
            if not x.found:
                continue
            area = (row_from, x.col_from, row_to, x.col_to)
            pos = f"{sh.name}!{range_address(*area)}"
            if x.name == "作業手順" and ab is not None:
                end_col = self._kyusho_start_or(ranges, x.col_to)
                self.place_work_steps_ab(sh, row_from, row_to, ab, end_col, old_p, detail_row, values)
                wrote = True
                continue
            text = join_cells(sh, area)
            if text:
                col = dest_cols[x.name]
                self.write(f"{col}{detail_row}", text, source_font(sh, min(row_from, row_to), min(x.col_from, x.col_to)))
                wrote = True
                values[x.name] = text
                self._log(old_p, x.name, "転記成功", pos, detail_row)
            elif x.name != "作業手順" and rules.RESERVE_SLOT_ON_MISS:
                self._log(old_p, x.name, "データ空欄のためスキップ", pos, 0)
        no_cell = sh.cell(row_from, 1)
        self.plan.details.append({"page": old_p, "sheet": sh.name, "rows": [row_from, row_to],
                                  "no": no_cell.text, "dest_row": detail_row if wrote else None, "values": values})
        if wrote:
            self.write(f"{rules.NO_COL_NEW}{detail_row}", _cell_value(no_cell), None)
            self.cur = detail_row + self.opt.pitch

    @staticmethod
    def _kyusho_start_or(ranges: list[BlockRange], fallback: int) -> int:
        """GetKyushoStartColOrDefault。"""
        for x in ranges:
            if x.name == "急所" and x.found:
                return x.col_from - 1 if x.col_from - 1 < fallback else fallback
        return fallback

    def place_work_steps_ab(self, sh: Sheet, row_from: int, row_to: int, ab, col_to: int, old_p: int,
                            target_row: int, values: dict[str, str]) -> None:
        val_a = join_cells(sh, (row_from, ab.col_a, row_to, ab.col_b - 1))
        val_b = join_cells(sh, (row_from, ab.col_b, row_to, col_to), strict=True)
        if not val_a and not val_b:
            return
        self.plan.ops.append({"op": "unmerge", "range": f"{rules.AB_NEW_COL_A_FROM}{target_row}:{rules.AB_NEW_COL_B_TO}{target_row}"})
        if val_a:
            self.plan.ops.append({"op": "merge", "range": f"{rules.AB_NEW_COL_A_FROM}{target_row}:{rules.AB_NEW_COL_A_TO}{target_row}"})
            self.write(f"{rules.AB_NEW_COL_A_FROM}{target_row}", val_a, source_font(sh, row_from, ab.col_a))
            values["作業手順(A)"] = val_a
        if val_b:
            self.write(f"{rules.AB_NEW_COL_B_FROM}{target_row}", val_b, source_font(sh, row_from, ab.col_b))
            values["作業手順(B)"] = val_b
        self.plan.debug.append(f"    [AB分担転記] {target_row}行 [{ab.name_a}] / [{ab.name_b}]")
        self._log(old_p, "作業手順(AB分担)", "転記成功", f"{sh.name}!{row_from}行", target_row)

    # ---------------- 写真・図
    def copy_shapes(self, sh: Sheet, old_p: int) -> None:
        while self.page < old_p:
            self._add_page(force=True)
        for shp in sh.shapes:
            if shp.type == rules.MSO_COMMENT:
                continue
            photo = shp.type in (rules.MSO_PICTURE, rules.MSO_LINKED_PICTURE)
            if not ((photo and self.opt.do_photo) or (not photo and self.opt.do_shape)):
                continue
            ref = self.shape_ref
            self.shape_ref += 1
            tname = shape_type_name(shp.type)
            self.plan.ops.append({"op": "shape", "ref": ref, "sheet": sh.name, "index": shp.index, "name": shp.name,
                                  "photo": photo, "page_row": page_start_row(old_p), "top": shp.top,
                                  "left": shp.left, "type_name": tname, "log_page": old_p})
            self._log(old_p, "写真" if photo else "図", f"位置サイズ保持で複製({tname})",
                      f"{sh.name}!{shp.name}", 0, shape_ref=ref)
            self.plan.ops[-1]["result_copy_fail"] = f"コピー失敗のためスキップ({tname})"
            self.plan.ops[-1]["result_paste_fail"] = f"貼付失敗のためスキップ({tname})"

    # ---------------- 仕上げ(承認済みの直し)
    def finish(self) -> None:
        total = self.page
        self.plan.new_pages = total
        if self.opt.fix_print_area:
            self.plan.ops.append({"op": "print_area", "range": f"$B$1:$Q${page_last_row(total)}"})
        if self.opt.fix_page_numbers:
            for p in range(1, total + 1):
                cell = "M2" if p == 1 else f"M{page_start_row(p)}"
                self.plan.ops.append({"op": "page_number", "cell": cell,
                                      "value": PAGE_NUMBER_FORMAT.format(total=total, page=p)})


def _cell_value(cell) -> Any:
    """Cells(r, 1).Value をそのまま渡す(数値は数値、空は None)。"""
    if cell.kind == "n":
        v = to_number(cell.text)
        return int(v) if v == int(v) else v
    if cell.kind == "e":
        return None
    return cell.text


def plan_transfer(book: Book, template: Sheet, options: Optional[Options] = None,
                  today: Optional[datetime.date] = None) -> Plan:
    """Main_Transfer の判定部分。旧書式ブックと原紙から配置計画を作る。"""
    options = options or Options()
    if not 1 <= options.pitch <= 7:
        raise TransferError("行間隔は 1〜7(空けなし〜6行空け)で指定してください。")
    if not (options.do_text or options.do_photo or options.do_shape):
        raise TransferError("転記対象を1つ以上選択してください。")
    pages = select_page_sheets(book)
    if not pages:
        raise TransferError("旧書式ブック内に対象シートが見つかりません。")
    problems = validate_template(template)
    if problems:
        raise TransferError(f"原紙シート[{rules.SHEET_TPL}]のレイアウトが想定と異なります。"
                            "原紙が破損しているか、別のシートに差し替わっている可能性があります。\n"
                            + "\n".join(problems))
    pl = _Placer(options, today)
    pl.plan.pages = [{"order": i, "sheet": p.sheet.name, "page_no": p.page_no, "how": p.how}
                     for i, p in enumerate(pages, 1)]
    pl.start()
    for i, p in enumerate(pages, 1):
        pl.plan.debug.append(f"--- 旧書式 {i}枚目[{p.sheet.name}] スキャン開始 ---")
        pl.scan_and_place(p.sheet, i)
    pl.finish()
    return pl.plan

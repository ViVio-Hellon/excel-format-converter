"""単体: 西暦変換・正規化・検索・ページ送り・ログ(解析報告 §15 の表と境界値)。"""
from __future__ import annotations

import datetime
import unittest

from format_converter.tenki import finder, layout, placer, rules
from format_converter.tenki.logbook import LogBook
from format_converter.tenki.model import sheet_from_dict
from format_converter.tenki.vbafunc import is_numeric, normalize_for_match, trim
from format_converter.tenki.wareki import convert_to_seireki

TODAY = datetime.date(2026, 10, 2)


def sheet(cells, merges=(), used=None, name="S"):
    rows = []
    for (r, c), v in cells.items():
        kind = "n" if isinstance(v, (int, float)) else "s"
        rows.append([r, c, kind, str(v), False, "000000"])
    if used is None:
        used = [1, 1, max([r for r, _ in cells] or [1]), max([c for _, c in cells] or [1])]
    return sheet_from_dict({"name": name, "visible": True, "used": used, "merges": [list(m) for m in merges],
                            "cells": rows})


class WarekiTest(unittest.TestCase):
    CASES = [
        ("H19年 9月 18日", "2007年9月18日"), ("平成19年8月16日", "2007年8月16日"), ("h19年9月18日", "2007年9月18日"),
        ("R3年5月1日", "2021年5月1日"), ("令和3年5月1日", "2021年5月1日"), ("S60年1月1日", "1985年1月1日"),
        ("昭和60年1月1日", "1985年1月1日"), ("２００７年８月１６日", "2007年8月16日"), ("2007年8月16日改訂", "2007年8月16日"),
        ("6年4月1日", "1994年4月1日"), ("18年10月17日", "2006年10月17日"), ("30年6月17日", "2018年6月17日"),
        ("10年　6月 20日", "1998年6月20日"), ("３０年　６月　１7日", "2018年6月17日"),
        ("H19年9月", "2007年9月1日"), ("H19年2月31日", "2007年2月31日"),
        ("H19年13月1日", "H19年13月1日"), ("1899年1月1日", "1899年1月1日"), ("2101年1月1日", "2101年1月1日"),
        ("H19.9.18", "H19.9.18"), ("大正5年1月1日", "大正5年1月1日"), ("T5年1月1日", "T5年1月1日"),
        ("制定H19年9月18日", "制定H19年9月18日"), ("2024/7/4", "2024年7月4日"), ("2012/06/08", "2012年6月8日"),
        ("9/18", "2026年9月18日"), ("", ""),
    ]

    def test_table(self):
        for src, want in self.CASES:
            with self.subTest(src=src):
                self.assertEqual(convert_to_seireki(src, TODAY)[0], want)


class NormalizeTest(unittest.TestCase):
    def test_spaces_removed(self):
        s = "a b　c d e f g⁠h﻿i\tj"
        self.assertEqual(normalize_for_match(s), "abcdefghij")

    def test_nothing_else_changes(self):
        self.assertEqual(normalize_for_match("ＮＯ No ｎｏ"), "ＮＯNoｎｏ")

    def test_trim_fullwidth(self):
        self.assertEqual(trim("　 ロック 　"), "ロック")

    def test_is_numeric(self):
        for s, want in (("1", True), (" 12 ", True), ("１２", True), ("1,000", True), ("1.5", True),
                        ("", False), ("No.1", False), ("１１－３－１", False), ("　", False)):
            with self.subTest(s=s):
                self.assertEqual(is_numeric(s), want)


class FinderTest(unittest.TestCase):
    def test_leftmost_column_wins(self):
        sh = sheet({(3, 2): "制定", (10, 1): "制定"})
        self.assertEqual(finder.find_keyword(sh, rules.SEARCH_RANGE, "制定"), (10, 1))

    def test_same_column_upper_wins(self):
        sh = sheet({(3, 1): "制定", (10, 1): "制定"})
        self.assertEqual(finder.find_keyword(sh, rules.SEARCH_RANGE, "制定"), (3, 1))

    def test_single_beats_join(self):
        sh = sheet({(2, 1): "急", (2, 2): "所", (5, 3): "急所"})
        self.assertEqual(finder.find_keyword(sh, rules.SEARCH_RANGE, "急所"), (5, 3))

    def test_join_fallback(self):
        sh = sheet({(4, 7): "急", (4, 8): "所"})
        self.assertEqual(finder.find_keyword(sh, rules.SEARCH_RANGE, "急所|成否"), (4, 7))

    def test_adjacent_skips_label_and_placeholder(self):
        sh = sheet({(2, 13): "改定", (2, 14): "　　年　　月　　日", (3, 13): "H23年8月18日"})
        self.assertEqual(finder.adjacent_value(sh, (2, 13), "改定|改訂"), ("H23年8月18日", "真下"))

    def test_adjacent_same_cell(self):
        sh = sheet({(2, 1): "分類Ｎ０  7-3-1-1", (2, 4): "区分", (4, 1): "ＮＯ"}, merges=[(2, 1, 3, 3)])
        self.assertEqual(finder.adjacent_value(sh, (2, 1), "分類ＮＯ|分類Ｎ０|分類NO|分類N0|分類"), ("7-3-1-1", "同一セル"))

    def test_kyu_is_not_a_label(self):
        """R3: 「急」1文字はラベル語に当たらない(14-5 の危険度レベル「急」の原因)。"""
        self.assertFalse(finder.is_label_like("急"))
        self.assertTrue(finder.is_label_like("急所"))


class LayoutTest(unittest.TestCase):
    def test_no_rows(self):
        sh = sheet({(1, 1): "ＮＯ", (6, 1): 1, (8, 1): 2.0, (9, 1): 0, (10, 1): -1, (11, 1): 1.5, (12, 1): "No.1", (14, 1): "3"})
        self.assertEqual(layout.no_rows(sh, 20), [6, 8, 14])

    def test_join_merged_topleft_belongs(self):
        sh = sheet({(11, 4): "長い注記", (11, 2): "手順"}, merges=[(11, 4, 15, 5)])
        self.assertEqual(layout.join_cells(sh, (11, 2, 12, 5)), "手順\n長い注記")
        self.assertEqual(layout.join_cells(sh, (11, 4, 12, 5), strict=True), "")

    def test_sheet_exclusion(self):
        from format_converter.tenki.model import Book
        names = ["RA", "RA-01", "表紙", "目次2", "ＲＡ", "作業標準"]
        book = Book("x", [sheet({(1, 1): "x"}, name=n) for n in names])
        self.assertEqual([p.sheet.name for p in layout.select_page_sheets(book)], ["ＲＡ", "作業標準"])


class PageTest(unittest.TestCase):
    def test_page_rows(self):
        self.assertEqual([placer.page_start_row(p) for p in (1, 2, 3, 4)], [1, 30, 53, 76])
        self.assertEqual([placer.page_last_row(p) for p in (1, 2, 3)], [29, 52, 75])

    def test_cursor_sequence(self):
        """1行空けで 9件目が27行、10件目が次ページの33行。行間隔7で 3件目25行・4件目33行。"""
        for pitch, expect in ((2, [11, 13, 15, 17, 19, 21, 23, 25, 27, 33]), (1, list(range(11, 28)) + [33]),
                              (7, [11, 18, 25, 33])):
            pl = placer._Placer(rules.Options.vba(pitch=pitch), TODAY)
            rows = []
            for _ in expect:
                pl.ensure_space(1)
                rows.append(pl.cur)
                pl.cur += pitch
            with self.subTest(pitch=pitch):
                self.assertEqual(rows, expect)


class LogBookTest(unittest.TestCase):
    def test_system_row_overwritten_like_vba(self):
        lb = LogBook(keep_system_rows=False)
        lb.write(1, "作業手順", "転記成功", "S!B6:E7", 11)
        lb.write(0, "(システム)", "2枚目を自動追加", "", 33)
        lb.write(1, "急所", "データ空欄のためスキップ", "S!F8:I9", 0)
        self.assertEqual(lb.rows(), [["1枚目", "作業手順", "転記成功", "S!B6:E7", "11行目"],
                                     ["1枚目", "急所", "データ空欄のためスキップ", "S!F8:I9", "33行目"]])

    def test_system_row_kept(self):
        lb = LogBook(keep_system_rows=True)
        lb.write(0, "(システム)", "2枚目を自動追加", "", 33)
        self.assertEqual(lb.rows(), [[None, "(システム)", "2枚目を自動追加", None, "33行目"]])


if __name__ == "__main__":
    unittest.main()

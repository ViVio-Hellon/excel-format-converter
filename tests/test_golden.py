"""golden: 旧書式4冊の配置計画が、VBA の実出力(転記結果・転記ログ)と一致するか。

Options.vba()(意図した差異を切った状態)で、値・書体・結合・印刷範囲・改ページ・転記ログの
すべてが VBA 実出力と同じであることを確かめる。Excel は使わない。
"""
from __future__ import annotations

import unittest

from format_converter.tenki.model import book_from_dict, sheet_from_dict
from format_converter.tenki.placer import plan_transfer
from format_converter.tenki.rules import Options

from .sheet_replay import ReplaySheet, load

CODES = ("7-1-2", "7-3-1-1", "11-3-1", "14-5")


def template_sheet():
    t = load("template.json")
    cells = [[c["r"], c["c"], "s" if isinstance(c["v"], str) else ("n" if c["v"] is not None else "e"),
              "" if c["v"] is None else str(c["v"]), c["font"]["bold"], c["font"]["color"]] for c in t["cells"]]
    return sheet_from_dict({"name": t["name"], "visible": True, "used": [1, 1, t["max_row"], 17],
                            "merges": t["merges"], "cells": cells})


def run(code: str, options: Options):
    book = book_from_dict(load(f"grids/{code}.json"))
    plan = plan_transfer(book, template_sheet(), options)
    sheet = ReplaySheet(load("template.json")).apply(plan.ops)
    return plan, sheet, load(f"expected/{code}.json")


class GoldenVbaTest(unittest.TestCase):
    """VBA と完全に同じになること。"""

    def test_values(self):
        for code in CODES:
            with self.subTest(code=code):
                _, sheet, exp = run(code, Options.vba())
                self.assertEqual(sheet.value_map(), exp["values"])

    def test_fonts(self):
        for code in CODES:
            with self.subTest(code=code):
                _, sheet, exp = run(code, Options.vba())
                self.assertEqual(sheet.meiryo_fonts(), exp["fonts"])

    def test_merges(self):
        for code in CODES:
            with self.subTest(code=code):
                _, sheet, exp = run(code, Options.vba())
                self.assertEqual(sorted(list(m) for m in sheet.merges), exp["merges"])

    def test_print_area_and_breaks(self):
        for code in CODES:
            with self.subTest(code=code):
                _, sheet, exp = run(code, Options.vba())
                self.assertEqual(f"'転記結果'!{sheet.print_area}", exp["print_area"])
                self.assertEqual(sorted(sheet.row_breaks), sorted(exp["row_breaks"]))

    def test_log(self):
        for code in CODES:
            with self.subTest(code=code):
                plan, _, exp = run(code, Options.vba())
                self.assertEqual(plan.log.rows(), exp["log"])

    def test_pages(self):
        expected_pages = {"7-1-2": 3, "7-3-1-1": 2, "11-3-1": 3, "14-5": 2}
        for code, n in expected_pages.items():
            with self.subTest(code=code):
                plan, sheet, exp = run(code, Options.vba())
                self.assertEqual(plan.new_pages, n)
                self.assertEqual(sheet.max_row, exp["max_row"])


class IntendedDifferenceTest(unittest.TestCase):
    """承認済みの直し(D2・D5)だけが VBA と違うこと。"""

    def test_print_area_covers_all_pages(self):
        for code, last in {"7-1-2": 75, "7-3-1-1": 52, "11-3-1": 75, "14-5": 52}.items():
            with self.subTest(code=code):
                _, sheet, _ = run(code, Options())
                self.assertEqual(sheet.print_area, f"$B$1:$Q${last}")

    def test_page_numbers(self):
        _, sheet, _ = run("7-1-2", Options())
        values = sheet.value_map()
        self.assertEqual(values["M2"], "全            3ページ中1")
        self.assertEqual(values["M30"], "全            3ページ中2")
        self.assertEqual(values["M53"], "全            3ページ中3")

    def test_only_page_numbers_differ_in_cells(self):
        for code in CODES:
            with self.subTest(code=code):
                _, sheet, exp = run(code, Options())
                got = sheet.value_map()
                diff = {k for k in set(got) | set(exp["values"]) if got.get(k) != exp["values"].get(k)}
                self.assertTrue(diff <= {"M2", "M30", "M53", "M76"}, diff)

    def test_system_log_rows_kept(self):
        plan, _, exp = run("7-1-2", Options())
        rows = plan.log.rows()
        system = [r for r in rows if r[1] == "(システム)"]
        self.assertEqual([r[2] for r in system], ["2枚目を自動追加", "3枚目を自動追加"])
        self.assertEqual(len(rows), len(exp["log"]) + 2)
        self.assertEqual([r for r in rows if r[1] != "(システム)"], exp["log"])


if __name__ == "__main__":
    unittest.main()

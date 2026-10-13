"""VBA 実出力がまだ無い旧書式(2026-10-13 受領の 9-1-1-3・9-5・切断機点検)。

照合先は tests/golden/predicted: VBA の手順を写した独立の試算(analysis/vba_sim.py)が出した、
書き込み・転記ログ・新ページ数。vba_sim は golden の4冊で VBA 実出力と一致を確かめてある。
VBA 実出力が届いたら、golden(test_golden.py)へ移す。
"""
from __future__ import annotations

import unittest

from format_converter.tenki.model import book_from_dict
from format_converter.tenki.placer import plan_transfer
from format_converter.tenki.rules import Options

from .sheet_replay import ReplaySheet, load
from .test_golden import template_sheet

EXTRA = ("9-1-1-3", "9-5", "切断機点検")


def _num(v):
    return int(v) if isinstance(v, float) and v.is_integer() else v


class MoreBooksTest(unittest.TestCase):
    def test_vba_options_match_the_vba_procedure(self):
        for code in EXTRA:
            with self.subTest(code=code):
                pred = load(f"predicted/{code}.json")
                plan = plan_transfer(book_from_dict(load(f"grids/{code}.json")), template_sheet(), Options.vba())
                writes = {}
                for op in plan.ops:
                    if op["op"] == "write":
                        writes[op["cell"]] = _num(op["value"])
                self.assertEqual(writes, {k: _num(v) for k, v in pred["writes"].items()})
                self.assertEqual(plan.log.rows(), pred["log"])
                self.assertEqual(plan.new_pages, pred["new_pages"])

    def test_default_options_build_a_sheet(self):
        """既定(承認済みの直し)でも計画が組め、印刷範囲は最終ページまで。"""
        last_row = {1: 29, 2: 52, 3: 75}
        for code in EXTRA:
            with self.subTest(code=code):
                plan = plan_transfer(book_from_dict(load(f"grids/{code}.json")), template_sheet(), Options())
                sheet = ReplaySheet(load("template.json")).apply(plan.ops)
                self.assertEqual(sheet.print_area, f"$B$1:$Q${last_row[plan.new_pages]}")


if __name__ == "__main__":
    unittest.main()

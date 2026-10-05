"""Excel ブリッジの受け渡し(Excel 無しで確かめられる部分)と、1冊の変換の通し。

- bridge.vbs read の出力(TSV)を読み戻すと、元の格子と同じになるか
- 配置計画を bridge.vbs apply が読む行にしたとき、操作がもれなく、日本語・改行・タブが壊れないか
- service.convert: 読み取りと書き込み(Excel)を差し替えて通しで動かし、結果と転記ログが VBA と合うか
"""
from __future__ import annotations

import tempfile
import unittest
from pathlib import Path
from unittest import mock

from format_converter import service
from format_converter.excel_bridge import runner
from format_converter.tenki.model import book_from_dict
from format_converter.tenki.placer import plan_transfer
from format_converter.tenki.rules import Options

from ._fakeproc import FakeProc, popen_factory
from .sheet_replay import load
from .test_golden import template_sheet

ROOT = Path(__file__).resolve().parent.parent


def read_tsv_like_bridge(grid: dict, end: bool = True) -> str:
    """bridge.vbs DumpSheet と同じ形の行を作る(試験用)。"""
    lines = []
    for i, sh in enumerate(grid["sheets"], 1):
        u = sh["used"]
        lines.append("\t".join(["S", str(i), runner.esc(sh["name"]), "1" if sh["visible"] else "0", *map(str, u)]))
        for r, c, kind, text, bold, color in sh["cells"]:
            b = "" if bold is None else ("1" if bold else "0")
            lines.append("\t".join(["C", str(r), str(c), kind, runner.esc(text), b, color or ""]))
        for m in sh["merges"]:
            lines.append("\t".join(["M", *map(str, m)]))
        for s in sh.get("shapes", []):
            lines.append("\t".join(["P", str(s["index"]), runner.esc(s["name"]), str(s["type"]), str(s["top"]),
                                    str(s["left"]), "1"]))
    if end:
        lines.append(f"END\t{len(grid['sheets'])}")
    return "\r\n".join(lines) + "\r\n"


class ReadOutputTest(unittest.TestCase):
    def test_roundtrip(self):
        for code in ("7-1-2", "11-3-1"):
            with self.subTest(code=code):
                grid = load(f"grids/{code}.json")
                with tempfile.TemporaryDirectory() as tmp:
                    p = Path(tmp) / "book.tsv"
                    p.write_bytes(read_tsv_like_bridge(grid).encode("utf-16"))
                    back = runner.parse_read_output(p, f"{code}.xls")
                self.assertEqual([s["name"] for s in back["sheets"]], [s["name"] for s in grid["sheets"]])
                for a, b in zip(back["sheets"], grid["sheets"]):
                    self.assertEqual(a["cells"], [list(x) for x in b["cells"]])
                    self.assertEqual(a["merges"], b["merges"])
                    self.assertEqual(a["used"], b["used"])

    def test_text_with_newline_tab_backslash(self):
        grid = {"sheets": [{"name": "作業標準\t１", "visible": True, "used": [1, 1, 1, 1], "merges": [],
                            "cells": [[1, 1, "s", "一行目\n二行目\tタブ\\円", True, None]],
                            "shapes": [{"index": 1, "name": "図 1", "type": 13, "top": 12.5, "left": 3.0}]}]}
        with tempfile.TemporaryDirectory() as tmp:
            p = Path(tmp) / "book.tsv"
            p.write_bytes(read_tsv_like_bridge(grid).encode("utf-16"))
            back = runner.parse_read_output(p)
        sh = back["sheets"][0]
        self.assertEqual(sh["name"], "作業標準\t１")
        self.assertEqual(sh["cells"][0], [1, 1, "s", "一行目\n二行目\tタブ\\円", True, None])
        self.assertEqual(sh["shapes"][0]["type"], 13)


    def test_unfinished_read_is_an_error(self):
        """終わりの印が無い(Excel 側で途中で止まった)読み取りは、失敗として断る。"""
        grid = load("grids/14-5.json")
        with tempfile.TemporaryDirectory() as tmp:
            p = Path(tmp) / "book.tsv"
            p.write_bytes(read_tsv_like_bridge(grid, end=False).encode("utf-16"))
            with self.assertRaises(runner.BridgeError):
                runner.parse_read_output(p)


class PlanLinesTest(unittest.TestCase):
    def test_every_op_is_written(self):
        book = book_from_dict(load("grids/7-1-2.json"))
        plan = plan_transfer(book, template_sheet(), Options())
        lines = runner.plan_lines(plan)
        kinds = [ln.split("\t")[0] for ln in lines]
        self.assertEqual(kinds[:3], ["names", "opt", "loghead"])
        ops = [op["op"] for op in plan.ops]
        self.assertEqual(kinds.count("write"), ops.count("write") + ops.count("page_number"))
        self.assertEqual(kinds.count("log"), ops.count("log"))
        self.assertEqual(kinds.count("page"), ops.count("add_page"))
        self.assertEqual(kinds.count("printarea"), 1)
        for ln in lines:
            self.assertNotIn("\n", ln)
            self.assertNotIn("\r", ln)

    def test_values_survive_escaping(self):
        book = book_from_dict(load("grids/7-3-1-1.json"))
        plan = plan_transfer(book, template_sheet(), Options.vba())
        writes = [op for op in plan.ops if op["op"] == "write" and isinstance(op["value"], str) and "\n" in op["value"]]
        self.assertTrue(writes)
        line = next(ln for ln in runner.plan_lines(plan) if ln.startswith(f"write\t{writes[0]['cell']}\t"))
        self.assertEqual(runner.unesc(line.split("\t")[3]), writes[0]["value"])

    def test_bridge_vbs_is_ascii_crlf(self):
        raw = (ROOT / "format_converter" / "excel_bridge" / "bridge.vbs").read_bytes()
        raw.decode("ascii")
        self.assertNotIn(b"\n", raw.replace(b"\r\n", b""))


class CscriptEndingTest(unittest.TestCase):
    """cscript が結果を書かずに終わったとき、画面に手がかり(終了コード・段階・cscript の出力)が出るか。

    0.1.2 までは「[Errno 2] No such file or directory: ...book.tsv」とだけ出ていた。
    """

    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.book = Path(self.tmp.name) / "7-1-2_押し加工品段替え作業.xls"
        self.book.write_bytes(b"old book")
        self.calls = []

    def tearDown(self):
        self.tmp.cleanup()

    def run_read(self, returncode: int, stdout: str, stderr: str, write: str = ""):
        def make(cmd):
            if write:
                Path(cmd[-2]).write_text(write, encoding="utf-8")          # read <book> <out> <options>
            return FakeProc(returncode, stdout.encode("cp932"), stderr.encode("cp932"))
        with mock.patch.object(runner, "cscript_path", return_value="cscript.exe"), \
                mock.patch.object(runner.subprocess, "Popen", side_effect=popen_factory(self.calls, make)):
            with self.assertRaises(runner.BridgeError) as cm:
                runner.read_book(self.book)
        return str(cm.exception)

    def test_script_never_started(self):
        msg = self.run_read(0, "", "入力エラー: 拡張子 \".vbs\" のスクリプト エンジンがありません。")
        self.assertIn("結果を書かずに終わりました", msg)
        self.assertIn("1行も動いていません", msg)
        self.assertIn("スクリプト エンジンがありません", msg)
        self.assertNotIn("Errno", msg)

    def test_stopped_after_a_step(self):
        msg = self.run_read(0, "step\tstart read\r\nstep\tstart excel\r\nstep\topen C:\\x.xls\r\n",
                            "bridge.vbs(140, 7) Microsoft VBScript 実行時エラー: 型が一致しません。: 'B'")
        self.assertIn("最後に通った段階: open C:\\x.xls", msg)
        self.assertIn("型が一致しません", msg)

    def test_script_error_exit_9(self):
        msg = self.run_read(9, "step\tstart read\r\nstep\tread sheet 1\r\n",
                            "script error at read sheet 1 row 3 col 5 (13: 型が一致しません。)")
        self.assertIn("終了コード 9", msg)
        self.assertIn("スクリプトが途中で止まりました", msg)
        self.assertIn("read sheet 1 row 3 col 5", msg)

    def test_unfinished_output_says_where(self):
        msg = self.run_read(0, "step\tstart read\r\nstep\tread sheet 2\r\n", "", write="S\t1\tA\t1\t1\t1\t1\t1\n")
        self.assertIn("最後まで終わりませんでした", msg)
        self.assertIn("最後に通った段階: read sheet 2", msg)

    def test_command_forces_vbscript_and_shows_errors(self):
        self.run_read(0, "", "")
        cmd, kw = self.calls[0]
        self.assertEqual(cmd[:4], ["cscript.exe", "//nologo", "//E:vbscript", "//I"])
        self.assertEqual(cmd[5:7], ["read", str(self.book)])
        self.assertIs(kw["stdin"], runner.subprocess.DEVNULL)


class ServiceTest(unittest.TestCase):
    """Excel の2か所を差し替えて、通しで動かす。"""

    def test_convert_7_1_2(self):
        book = book_from_dict(load("grids/7-1-2.json"))
        calls = {}

        def fake_apply(plan, template, old_book, out_path, **_):
            calls["old_book"] = old_book
            calls["plan"] = plan
            out_path.write_bytes(b"xlsx")
            return runner.ApplyResult(saved=out_path)

        with tempfile.TemporaryDirectory() as tmp, \
                mock.patch.object(runner, "read_book", return_value=book), \
                mock.patch.object(runner, "apply_plan", side_effect=fake_apply):
            src = Path(tmp) / "7-1-2.xls"
            src.write_bytes(b"")
            progress = []
            res = service.convert(src, ROOT / "templates_xlsx" / "原紙_作業標準.xlsx", Path(tmp), Options(),
                                  lambda pct, msg: progress.append(pct))
            self.assertTrue(Path(res.output).is_file())
            self.assertTrue(Path(res.output).name.startswith("転記結果_7-1-2_"))
        self.assertIsNone(calls["old_book"])                 # 文字列だけなら旧ブックを開き直さない
        self.assertEqual((res.old_pages, res.new_pages, res.details_written), (3, 3, 24))
        expected = load("expected/7-1-2.json")["log"]
        self.assertEqual([r for r in res.log_rows if r[1] != "(システム)"], expected)
        self.assertEqual(progress[-1], 100)
        self.assertIn("旧書式 3ページ → 新書式 3ページ", res.summary())

    def test_shape_failures_change_log_text(self):
        book = book_from_dict(load("grids/14-5.json"))
        from format_converter.tenki.model import Shape
        book.sheets[1].shapes = [Shape(1, "図 1", 13, 10.0, 20.0), Shape(2, "コメント", 4, 0, 0),
                                 Shape(3, "四角形 2", 1, 30.0, 40.0)]

        def fake_apply(plan, template, old_book, out_path, **_):
            out_path.write_bytes(b"xlsx")
            return runner.ApplyResult(saved=out_path, shapes={0: "ok", 1: "paste"}, shape_errors={1: "1004: x"})

        with tempfile.TemporaryDirectory() as tmp, \
                mock.patch.object(runner, "read_book", return_value=book), \
                mock.patch.object(runner, "apply_plan", side_effect=fake_apply):
            src = Path(tmp) / "14-5.xls"
            src.write_bytes(b"")
            res = service.convert(src, ROOT / "templates_xlsx" / "原紙_作業標準.xlsx", Path(tmp),
                                  Options(do_photo=True, do_shape=True))
        shape_rows = [r for r in res.log_rows if r[1] in ("写真", "図")]
        self.assertEqual([r[2] for r in shape_rows], ["位置サイズ保持で複製(画像)", "貼付失敗のためスキップ(オートシェイプ)"])
        self.assertEqual((res.shapes_ok, res.shapes_failed), (1, 1))


class OutputNameTest(unittest.TestCase):
    def test_unique_name(self):
        import datetime
        now = datetime.datetime(2026, 10, 2, 9, 30, 0)
        with tempfile.TemporaryDirectory() as tmp:
            first = service.output_path(Path("a/7-1-2.xls"), Path(tmp), now)
            self.assertEqual(first.name, "転記結果_7-1-2_20261002_093000.xlsx")
            first.write_bytes(b"")
            self.assertEqual(service.output_path(Path("a/7-1-2.xls"), Path(tmp), now).name,
                             "転記結果_7-1-2_20261002_093000_2.xlsx")


if __name__ == "__main__":
    unittest.main()

"""ほかのプログラムに渡すパスを実際の場所に直す(Microsoft Store 版 Python の AppData 振り替え)。

0.1.3 まで、Store 版の Python では作業フォルダ(AppData)に作った read_xxx が cscript から見えず、
「script error at create …\\book.tsv (76: パスが見つかりません。)」で読み取りが失敗していた。
ここでは振り替えを `os.path.realpath` の差し替えで再現する。
"""
from __future__ import annotations

import os
import tempfile
import unittest
from unittest import mock

from format_converter import config, winpaths
from format_converter.excel_bridge import runner
from format_converter.tenki.model import book_from_dict
from format_converter.tenki.placer import plan_transfer
from format_converter.tenki.rules import Options

from ._fakeproc import FakeProc, popen_factory
from .sheet_replay import load
from .test_golden import template_sheet

REAL = os.path.join(os.sep, "real", "Packages", "PythonSoftwareFoundation.Python.3.12_qbz5n2kfra8p0",
                    "LocalCache", "Local", "ExcelFormatConverter", "work")


def store_like_realpath(p):
    """作業フォルダの中だけ、Store 版のように振り替え先を返す。"""
    s = os.fspath(p)
    work = str(config.WORK_DIR)
    return REAL + s[len(work):] if s.startswith(work) else s


class RealPathTest(unittest.TestCase):
    def test_existing_folder_is_resolved(self):
        config.WORK_DIR.mkdir(parents=True, exist_ok=True)
        with mock.patch.object(winpaths.os.path, "realpath", side_effect=store_like_realpath):
            self.assertEqual(winpaths.real_path(config.WORK_DIR), REAL)
            self.assertEqual(winpaths.redirected(config.WORK_DIR), REAL)

    def test_new_file_uses_the_real_parent(self):
        config.WORK_DIR.mkdir(parents=True, exist_ok=True)
        with mock.patch.object(winpaths.os.path, "realpath", side_effect=store_like_realpath):
            self.assertEqual(winpaths.real_path(config.WORK_DIR / "book.tsv"), os.path.join(REAL, "book.tsv"))

    def test_plain_python_keeps_the_path(self):
        with tempfile.TemporaryDirectory() as tmp:
            real_tmp = os.path.realpath(tmp)
            self.assertEqual(winpaths.real_path(real_tmp), real_tmp)
            self.assertEqual(winpaths.redirected(real_tmp), "")

    def test_long_path_prefix_is_not_handed_to_excel(self):
        with mock.patch.object(winpaths.os.path, "realpath", return_value="\\\\?\\C:\\very\\long"):
            self.assertEqual(winpaths.real_path("C:\\short"), "C:\\short")

    def test_store_python_is_detected(self):
        store = r"C:\Users\u\AppData\Local\Microsoft\WindowsApps\PythonSoftwareFoundation.Python.3.12_qbz5n2kfra8p0\pythonw.exe"
        with mock.patch.object(winpaths.sys, "executable", store):
            self.assertTrue(winpaths.store_python())
        with mock.patch.object(winpaths.sys, "executable", r"C:\Users\u\AppData\Local\Programs\Python\Python312\pythonw.exe"):
            self.assertFalse(winpaths.store_python())


class BridgeGetsRealPathsTest(unittest.TestCase):
    """cscript に渡す引数が、振り替え先(実際の場所)になっているか。"""

    def setUp(self):
        self.calls = []
        self.fake_popen = popen_factory(self.calls, lambda cmd: FakeProc(0))

    def test_read_passes_the_real_work_folder(self):
        config.WORK_DIR.mkdir(parents=True, exist_ok=True)
        book = config.WORK_DIR / "uploads" / "abc" / "7-1-2_押し加工品段替え作業.xls"
        book.parent.mkdir(parents=True, exist_ok=True)
        book.write_bytes(b"old")
        with mock.patch.object(winpaths.os.path, "realpath", side_effect=store_like_realpath), \
                mock.patch.object(runner, "cscript_path", return_value="cscript.exe"), \
                mock.patch.object(runner.subprocess, "Popen", side_effect=self.fake_popen):
            with self.assertRaises(runner.BridgeError):
                runner.read_book(book)
        args = self.calls[0][0][5:]
        self.assertEqual(args[0], "read")
        self.assertEqual(args[1], os.path.join(REAL, "uploads", "abc", book.name))
        self.assertTrue(args[2].startswith(os.path.join(REAL, "read_")), args[2])
        self.assertTrue(args[2].endswith("book.tsv"))
        self.assertTrue(args[3].startswith(os.path.join(REAL, "read_")) and args[3].endswith("options.tsv"), args[3])

    def test_apply_passes_real_paths(self):
        config.WORK_DIR.mkdir(parents=True, exist_ok=True)
        plan = plan_transfer(book_from_dict(load("grids/7-1-2.json")), template_sheet(), Options())
        out_dir = config.WORK_DIR / "output"
        out_dir.mkdir(exist_ok=True)
        with mock.patch.object(winpaths.os.path, "realpath", side_effect=store_like_realpath), \
                mock.patch.object(runner, "cscript_path", return_value="cscript.exe"), \
                mock.patch.object(runner.subprocess, "Popen", side_effect=self.fake_popen):
            with self.assertRaises(runner.BridgeError):
                runner.apply_plan(plan, config.BUNDLED_TEMPLATE, None, out_dir / "転記結果_x.xlsx")
        args = self.calls[0][0][5:]
        self.assertEqual(args[0], "apply")
        self.assertTrue(args[1].startswith(os.path.join(REAL, "apply_")) and args[1].endswith("plan.tsv"), args[1])
        self.assertEqual(args[3], "-")
        self.assertEqual(args[4], os.path.join(REAL, "output", "転記結果_x.xlsx"))
        self.assertTrue(args[5].startswith(os.path.join(REAL, "apply_")) and args[5].endswith("result.tsv"), args[5])


if __name__ == "__main__":
    unittest.main()

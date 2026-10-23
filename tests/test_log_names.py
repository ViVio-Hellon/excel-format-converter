"""記録の置き場所: ツール名のフォルダを作り、その中に、ツール名を頭に付けた名前で書く。

共有フォルダを置き場所にすると、ほかのツール(db-viewer など)の記録と同じ場所に並ぶ。以前は
`記録_<PC名>_日付.jsonl` が同じ名前になり、2つのツールが1つのファイルに書き混ぜていた。
フォルダとファイル名の両方にツール名を入れて、取り出したあとも開かずに分かるようにする。
"""
from __future__ import annotations

import logging
import tempfile
import unittest
from datetime import date
from pathlib import Path

from format_converter import config, logging_utils, timing, trace, user_settings

TOOL = config.TOOL_NAME


class LogNameTest(unittest.TestCase):
    def test_tool_name_is_the_local_folder_name(self):
        self.assertEqual(TOOL, "ExcelFormatConverter")

    def test_every_file_starts_with_the_tool_name(self):
        pc = trace.pc_name()
        self.assertEqual(trace.file_for(date(2026, 10, 23)).name, f"{TOOL}_記録_{pc}_20261023.jsonl")
        self.assertEqual(logging_utils.log_path_for(date(2026, 10, 23)).name, f"{TOOL}_{pc}_20261023.log")
        self.assertEqual(timing.CSV_NAME, f"{TOOL}_転記時間.csv")

    def test_files_live_in_the_tool_folder(self):
        self.assertEqual(config.LOG_DIR.name, TOOL)
        self.assertEqual(trace.file_for().parent, config.LOG_DIR)
        self.assertEqual(logging_utils.log_path_for(date.today()).parent, config.LOG_DIR)

    def test_shared_folder_gets_a_tool_subfolder(self):
        before = config.LOG_DIR
        with tempfile.TemporaryDirectory() as shared:
            try:
                user_settings.save(config.KEY_LOG_DIR, shared)
                state = logging_utils.apply_settings()
                self.assertEqual(Path(state["dir"]), Path(shared) / TOOL)
                trace.event("test.where", "置き場所の試験")
                logging.getLogger("format_converter.test").warning("置き場所の試験")
                names = sorted(p.name for p in (Path(shared) / TOOL).iterdir())
                self.assertIn(trace.file_for().name, names)
                self.assertIn(logging_utils.log_path_for(date.today()).name, names)
                self.assertEqual([p.name for p in Path(shared).iterdir()], [TOOL])   # 置き場所の直下には何も書かない
            finally:
                user_settings.save(config.KEY_LOG_DIR, "")
                logging_utils.set_log_dir(before)

    def test_cleanup_only_touches_this_tools_old_files(self):
        with tempfile.TemporaryDirectory() as d:
            before = config.LOG_DIR
            config.LOG_DIR = Path(d)
            try:
                pc = trace.pc_name()
                old = [f"{TOOL}_記録_{pc}_20200101.jsonl", f"{TOOL}_{pc}_20200101.log"]
                keep = [f"{TOOL}_記録_{pc}_{date.today():%Y%m%d}.jsonl", f"DBViewer_記録_{pc}_20200101.jsonl",
                        f"記録_{pc}_20200101.jsonl", f"{TOOL}_転記時間.csv"]
                for n in old + keep:
                    (Path(d) / n).write_text("x", encoding="utf-8")
                self.assertEqual(trace.cleanup(30), 2)
                self.assertEqual(sorted(p.name for p in Path(d).iterdir()), sorted(keep))
            finally:
                config.LOG_DIR = before


if __name__ == "__main__":
    unittest.main()

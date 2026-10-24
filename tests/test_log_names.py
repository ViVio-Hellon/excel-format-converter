"""ログの置き場所と名前の決まり(日報複合ツールに合わせる)。

1. <ログの出力パス>/<ツールID>/ に書く。出力パスの直下には置かない。ツールIDは formatconverter
2. ファイル名は「formatconverter_」で始め、種類・日付・PC 名を入れる(PC 名は必ず)
3. 出力パスを決めていない・届かないときは、この端末のローカルの logs/formatconverter/ に同じ形で。止めない
4. 前の場所・前の名前のログは移さない・消さない・もう書かない。読む・探す・片付けるときは前の自分のログも見る
5. ほかのツールのファイル・フォルダは読まない・消さない。消すのは自分のツールの、この端末のものだけ
"""
from __future__ import annotations

import json
import logging
import tempfile
import unittest
from datetime import date, timedelta
from pathlib import Path

from format_converter import config, logging_utils, timing, trace, user_settings

TOOL = config.TOOL_ID


class LogRulesTest(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.shared = Path(self.tmp.name) / "共有ログ"
        self.shared.mkdir()
        self.before = config.LOG_DIR
        self.pc = trace.pc_name()
        self.today = f"{date.today():%Y%m%d}"

    def tearDown(self):
        user_settings.save(config.KEY_LOG_DIR, "")
        logging_utils.set_log_dir(self.before)
        self.tmp.cleanup()

    def use_shared(self):
        user_settings.save(config.KEY_LOG_DIR, str(self.shared))
        return logging_utils.apply_settings()

    # 1・2
    def test_tool_id_folder_and_names(self):
        self.assertEqual(TOOL, "formatconverter")
        state = self.use_shared()
        self.assertEqual(Path(state["dir"]), self.shared / TOOL)
        trace.event("test.where", "置き場所の試験")
        logging.getLogger("format_converter.test").warning("置き場所の試験")
        timing.write_csv(config.LOG_DIR, timing.Timings(), outcome="成功", source="x.xls")
        self.assertEqual([p.name for p in self.shared.iterdir()], [TOOL])       # 出力パスの直下には置かない
        names = sorted(p.name for p in (self.shared / TOOL).iterdir())
        self.assertEqual(names, sorted([f"{TOOL}_記録_{self.pc}_{self.today}.jsonl", f"{TOOL}_{self.pc}_{self.today}.log",
                                        f"{TOOL}_転記時間_{self.pc}.csv"]))
        for n in names:
            self.assertTrue(n.startswith(f"{TOOL}_") and self.pc in n, n)
        rec = json.loads(trace.file_for().read_text(encoding="utf-8").splitlines()[-1])
        self.assertEqual(rec["tool"], TOOL)                                      # 記録の行にもツールID

    # 3
    def test_unreachable_path_falls_back_to_local_logs(self):
        (Path(self.tmp.name) / "ファイル").write_text("x", encoding="utf-8")
        user_settings.save(config.KEY_LOG_DIR, str(Path(self.tmp.name) / "ファイル" / "下"))   # 作れない場所
        state = logging_utils.apply_settings()
        self.assertTrue(state["problem"])
        self.assertEqual(Path(state["dir"]), config.DEFAULT_LOG_DIR)
        self.assertEqual(config.DEFAULT_LOG_DIR.name, TOOL)
        self.assertTrue(trace.event("test.fallback", "ローカルへ"))         # 止まらない
        self.assertTrue(trace.file_for().is_file())

    # 4
    def test_previous_logs_are_read_but_not_written_or_moved(self):
        self.use_shared()
        day = self.today
        old_shared = self.shared / f"記録_{self.pc}_{day}.jsonl"           # 0.2.0 まで(db-viewer と同じ名前)
        old_shared.write_text("\n".join(json.dumps(r, ensure_ascii=False) for r in [
            {"t": "2026-10-23T10:00:00.000", "lv": "ERROR", "ev": "job.failed", "rid": "aaaa1111", "ver": "0.1.4", "pc": self.pc},
            {"t": "2026-10-23T10:01:00.000", "lv": "ERROR", "ev": "save.failed", "rid": "dbv22222", "ver": "0.32.0", "pc": self.pc},
        ]) + "\n", encoding="utf-8")
        old_dir = self.shared / "ExcelFormatConverter"                       # 0.2.1
        old_dir.mkdir()
        (old_dir / f"ExcelFormatConverter_記録_{self.pc}_{day}.jsonl").write_text(json.dumps(
            {"t": "2026-10-23T11:00:00.000", "lv": "ERROR", "ev": "job.failed", "rid": "bbbb3333", "ver": "0.2.1",
             "pc": self.pc}) + "\n", encoding="utf-8")
        trace.event("test.new", "新しい記録", level="ERROR", rid="cccc4444")
        rids = {r.get("rid") for r in trace.read(7, only_problems=True)}
        self.assertIn("aaaa1111", rids)        # 前の名前の、このツールの行
        self.assertIn("bbbb3333", rids)        # 0.2.1 の場所
        self.assertIn("cccc4444", rids)        # いまの場所
        self.assertNotIn("dbv22222", rids)     # db-viewer の行は読まない
        self.assertTrue(trace.chain("aaaa1111")["found"])
        self.assertFalse((self.shared / f"記録_{self.pc}_{day}.jsonl").read_text(encoding="utf-8").count("cccc4444"))

    # 4・5
    def test_cleanup_only_this_tools_old_files_on_this_pc(self):
        self.use_shared()
        old_day = f"{date.today() - timedelta(days=400):%Y%m%d}"
        pc = self.pc
        mine_now = [self.shared / TOOL / f"{TOOL}_記録_{pc}_{old_day}.jsonl", self.shared / TOOL / f"{TOOL}_{pc}_{old_day}.log"]
        (self.shared / "ExcelFormatConverter").mkdir()
        mine_old = [self.shared / "ExcelFormatConverter" / f"ExcelFormatConverter_記録_{pc}_{old_day}.jsonl",
                    self.shared / "ExcelFormatConverter" / f"ExcelFormatConverter_{pc}_{old_day}.log",
                    self.shared / f"format_converter_{pc}_{old_day}.log"]
        for d in ("dbviewer", "nippou", "kanban", "inspection"):
            (self.shared / d).mkdir()
        keep = [self.shared / f"記録_{pc}_{old_day}.jsonl",                             # db-viewer と共有だった
                self.shared / TOOL / f"{TOOL}_記録_ほかのPC_{old_day}.jsonl",           # ほかの端末
                self.shared / TOOL / f"{TOOL}_記録_{pc}_{self.today}.jsonl",            # 新しい
                self.shared / "dbviewer" / f"dbviewer_{pc}_{old_day}.log",              # ほかのツール
                self.shared / "nippou" / f"nippou_動作記録_{pc}.log",
                self.shared / f"dbviewer_{pc}_{old_day}.log"]
        for p in mine_now + mine_old + keep:
            p.parent.mkdir(parents=True, exist_ok=True)
            p.write_text("x", encoding="utf-8")
        self.assertEqual(trace.cleanup(30), len(mine_now + mine_old))
        for p in mine_now + mine_old:
            self.assertFalse(p.exists(), p)
        for p in keep:
            self.assertTrue(p.exists(), p)


if __name__ == "__main__":
    unittest.main()

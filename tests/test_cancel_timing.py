"""中断と時間の測定(0.2.0)。

- jobs: 中断を受け付ける処理に合図が届き、「中断」で終わる
- runner: 中断の合図ファイルを作る / bridge.vbs が止まらなければ cscript と Excel を止める / 時間切れも同じ
- runner: 段の行(step <TAB> 段 <TAB> Timer)から段ごとの秒を出し、シート名を付けて timings に足す
- service: 成功・中断・失敗のどれでも `転記時間.csv` に1行残る。結果に合計と内訳が載る
- 画面の API: /api/convert/cancel
"""
from __future__ import annotations

import csv
import tempfile
import threading
import time
import unittest
from pathlib import Path
from unittest import mock

from format_converter import config, jobs, service, timing
from format_converter.excel_bridge import runner
from format_converter.tenki.model import book_from_dict
from format_converter.tenki.rules import Options

from ._fakeproc import FakeProc, popen_factory
from ._web import auth, make_client
from .sheet_replay import load

ROOT = Path(__file__).resolve().parent.parent
TEMPLATE = ROOT / "templates_xlsx" / "原紙_作業標準.xlsx"


def wait_until(cond, timeout=5.0):
    end = time.time() + timeout
    while time.time() < end:
        if cond():
            return True
        time.sleep(0.02)
    return False


class JobCancelTest(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.reg = jobs.JobRegistry(store_path=Path(self.tmp.name) / "jobs.json")

    def tearDown(self):
        self.tmp.cleanup()

    def test_cancellable_job_stops_with_cancelled_state(self):
        def work(progress, cancel):
            progress(10, "読み取っています")
            if not cancel.wait(5):
                return "終わってしまった"
            raise jobs.JobCancelled("中断しました(試験)。")
        job = self.reg.start("convert", "書式変換: x.xls", work, cancellable=True)
        self.assertTrue(job.cancellable)
        self.assertTrue(wait_until(lambda: job.message == "読み取っています"))
        self.assertIs(self.reg.request_cancel(), job)
        self.assertTrue(job.cancel_requested)
        self.assertTrue(wait_until(lambda: not job.is_running))
        self.assertEqual(job.state, jobs.STATE_CANCELLED)
        self.assertEqual(job.error, "中断しました(試験)。")
        self.assertIn("中断しています", [s.label for s in job.steps])

    def test_job_without_cancel_cannot_be_cancelled(self):
        gate = threading.Event()
        self.reg.start("other", "ほかの処理", lambda progress: gate.wait(5))
        self.assertIsNone(self.reg.request_cancel())
        gate.set()
        self.assertTrue(wait_until(lambda: self.reg.running() is None))

    def test_nothing_running(self):
        self.assertIsNone(self.reg.request_cancel())


class RunnerCancelTest(unittest.TestCase):
    """cscript の代わりの偽プロセスで、中断と時間切れの止め方を見る。"""

    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.flag = Path(self.tmp.name) / "cancel.flag"
        self.calls = []

    def tearDown(self):
        self.tmp.cleanup()

    def run_bridge(self, make, **kw):
        with mock.patch.object(runner, "cscript_path", return_value="cscript.exe"), \
                mock.patch.object(runner.subprocess, "Popen", side_effect=popen_factory(self.calls, make)):
            return runner._run(["read", "x"], "旧書式ブックの読み取り", kw.pop("timeout_sec", 60), **kw)

    def test_cancel_writes_the_flag_and_bridge_exits_10(self):
        cancel = threading.Event()

        def on_wait(proc):
            cancel.set()                                 # 1回目の見張りの前に「中断」が押された
            if self.flag.exists():
                proc.hang = False                        # bridge.vbs が合図を見て、Excel を閉じて終わる
        make = lambda cmd: FakeProc(runner.EXIT_CANCELLED, b"step\tstart read\t100.0\r\n", b"cancelled at read sheet 1",
                                    hang=True, on_wait=on_wait)
        with self.assertRaises(runner.BridgeCancelled) as cm:
            self.run_bridge(make, cancel=cancel, cancel_file=self.flag)
        self.assertTrue(self.flag.exists())
        self.assertIn("中断しました", str(cm.exception))
        self.assertIn("Excel は閉じました", str(cm.exception))

    def test_bridge_that_does_not_stop_is_killed_with_excel(self):
        cancel = threading.Event()
        cancel.set()
        made = []

        def make(cmd):
            made.append(FakeProc(0, b"step\tstart read\t1.0\r\nexcel\t4242\r\n", b"", hang=True))
            return made[-1]
        with mock.patch.object(runner, "_pid_of_window", return_value=5150), \
                mock.patch.object(runner.os, "kill") as kill:
            with self.assertRaises(runner.BridgeCancelled) as cm:
                self.run_bridge(make, cancel=cancel, cancel_file=self.flag, grace_sec=0.3)
        self.assertTrue(made[0].killed)
        kill.assert_called_once()
        self.assertEqual(kill.call_args[0][0], 5150)
        self.assertIn("プロセス 5150", str(cm.exception))

    def test_timeout_stops_cscript_and_excel(self):
        with mock.patch.object(runner, "_pid_of_window", return_value=77), \
                mock.patch.object(runner.os, "kill") as kill:
            with self.assertRaises(runner.BridgeError) as cm:
                self.run_bridge(lambda cmd: FakeProc(0, b"excel\t1\r\n", b"", hang=True), timeout_sec=0.3)
        self.assertNotIsInstance(cm.exception, runner.BridgeCancelled)
        self.assertIn("秒で終わりませんでした", str(cm.exception))
        self.assertEqual(kill.call_args[0][0], 77)

    def test_steps_are_streamed_and_timed(self):
        seen = []
        out = (b"step\tstart read\t100.00\r\nstep\tstart excel\t100.25\r\nstep\topen C:\\x.xls\t102.25\r\n"
               b"step\tdone\t105.75\r\n")
        ran = self.run_bridge(lambda cmd: FakeProc(0, out, b""), on_step=seen.append)
        self.assertEqual(seen, ["start read", "start excel", "open C:\\x.xls", "done"])
        self.assertEqual(ran.durations(), [("start read", 0.25), ("start excel", 2.0), ("open C:\\x.xls", 3.5),
                                           ("done", 0.0)])

    def test_timer_across_midnight(self):
        ran = runner.RunOutput(0, "", "", [runner.BridgeStep("a", 86399.5, 0), runner.BridgeStep("b", 0.5, 0)])
        self.assertEqual(ran.durations()[0], ("a", 1.0))


class ReadTimingTest(unittest.TestCase):
    """read_book: 段の秒にシート名が付いて timings に入る。読んだ・飛ばしたシートとセルの数も。"""

    def test_read_book_records_named_sheet_steps(self):
        config.WORK_DIR.mkdir(parents=True, exist_ok=True)
        book = Path(tempfile.mkdtemp(dir=config.WORK_DIR)) / "b.xls"
        book.write_bytes(b"x")
        tsv = ("S\t1\t作業標準１\t1\t1\t1\t10\t5\t1\nC\t1\t1\ts\t分類No\t0\t000000\n"
               "S\t2\tRA\t1\t1\t1\t30\t30\t0\nEND\t2\n")
        steps = (b"step\tstart read\t10.0\r\nstep\tstart excel\t10.1\r\nstep\topen b.xls\t12.1\r\n"
                 b"step\tcreate o\t12.6\r\nstep\tread sheet 1/2\t12.7\r\nstep\tskip sheet 2/2\t15.7\r\n"
                 b"step\tstop excel\t15.8\r\nstep\tdone\t16.8\r\n")

        def make(cmd):
            Path(cmd[-2]).write_bytes(tsv.encode("utf-16"))
            return FakeProc(0, steps, b"")
        t = timing.Timings()
        with mock.patch.object(runner, "cscript_path", return_value="cscript.exe"), \
                mock.patch.object(runner.subprocess, "Popen", side_effect=popen_factory([], make)):
            runner.read_book(book, timings=t)
        labels = {r.label: round(r.sec, 2) for r in t.rows}
        self.assertEqual(labels["Excel の起動"], 2.0)
        self.assertEqual(labels["旧書式ブックを開く"], 0.5)
        self.assertEqual(labels["シート「作業標準１」を読む"], 3.0)
        self.assertEqual(labels["シート「RA」(使わないので中身は読まない)"], 0.1)
        self.assertEqual(labels["Excel の終了"], 1.0)
        self.assertEqual((t.sheets_read, t.sheets_skipped, t.cells_read), (1, 1, 50))
        self.assertAlmostEqual(t.by_column()["read_sheets"], 3.2, places=2)

    def test_page_sheet_left_unread_is_an_error(self):
        data = {"sheets": [{"name": "作業標準", "visible": True, "read": False}]}
        with self.assertRaises(runner.BridgeError):
            runner._check_read_sheets(data)
        runner._check_read_sheets({"sheets": [{"name": "RA1", "visible": True, "read": False},
                                              {"name": "非表示", "visible": False, "read": False}]})


class ServiceTimingTest(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.dir = Path(self.tmp.name)
        self.src = self.dir / "7-1-2.xls"
        self.src.write_bytes(b"")
        self.csv = config.LOG_DIR / timing.csv_name()
        if self.csv.exists():
            self.csv.unlink()

    def tearDown(self):
        self.tmp.cleanup()

    def rows(self):
        with open(self.csv, encoding="utf-8-sig", newline="") as f:
            return list(csv.reader(f))

    def test_success_records_total_breakdown_and_csv(self):
        def fake_read(path, *, timings=None, **_):
            timings.add("excel_start_read", "Excel の起動", 2.0)
            timings.add("read_sheets", "シート「作業標準１」を読む", 3.0)
            return book_from_dict(load("grids/7-1-2.json"))

        def fake_apply(plan, template, old_book, out_path, *, timings=None, **_):
            timings.add("write", "新書式へ書き込む", 4.0)
            out_path.write_bytes(b"xlsx")
            return runner.ApplyResult(saved=out_path)
        with mock.patch.object(runner, "read_book", side_effect=fake_read), \
                mock.patch.object(runner, "apply_plan", side_effect=fake_apply):
            res = service.convert(self.src, TEMPLATE, self.dir, Options())
        labels = [t["label"] for t in res.timings]
        self.assertEqual(labels[:2], ["Excel の起動", "シート「作業標準１」を読む"])
        self.assertIn("原紙の確認", labels)
        self.assertIn("配置計画", labels)
        self.assertIn("新書式へ書き込む", labels)
        self.assertGreaterEqual(res.total_sec, 0)
        self.assertIn("秒 / 転記結果_7-1-2_", res.summary())
        self.assertEqual(Path(res.timing_csv), self.csv)
        head, row = self.rows()
        self.assertEqual(head[:4], ["日時", "結果", "旧書式ブック", "合計秒"])
        self.assertEqual(row[1:3], ["成功", "7-1-2.xls"])
        self.assertEqual(row[head.index("Excel起動(読み)")], "2.00")
        self.assertEqual(row[head.index("書き込み")], "4.00")
        self.assertEqual(row[head.index("新ページ")], "3")

    def test_cancel_during_read_is_recorded(self):
        def fake_read(path, *, timings=None, **_):
            timings.add("excel_start_read", "Excel の起動", 1.5)
            raise runner.BridgeCancelled("旧書式ブックの読み取りを中断しました。Excel は閉じました。")
        with mock.patch.object(runner, "read_book", side_effect=fake_read):
            with self.assertRaises(jobs.JobCancelled) as cm:
                service.convert(self.src, TEMPLATE, self.dir, Options())
        self.assertIn("中断しました", str(cm.exception))
        head, row = self.rows()
        self.assertEqual(row[1], "中断")
        self.assertEqual(row[head.index("Excel起動(読み)")], "1.50")

    def test_cancel_before_writing(self):
        cancel = threading.Event()

        def fake_read(path, **_):
            cancel.set()                             # 読み取りの最中に「中断」が押された(読み取りは終わった)
            return book_from_dict(load("grids/7-1-2.json"))
        with mock.patch.object(runner, "read_book", side_effect=fake_read), \
                mock.patch.object(runner, "apply_plan") as apply:
            with self.assertRaises(jobs.JobCancelled):
                service.convert(self.src, TEMPLATE, self.dir, Options(), cancel=cancel)
        apply.assert_not_called()
        self.assertEqual(self.rows()[1][1], "中断")

    def test_failure_is_recorded(self):
        with mock.patch.object(runner, "read_book", side_effect=runner.BridgeError("開けません")):
            with self.assertRaises(runner.BridgeError):
                service.convert(self.src, TEMPLATE, self.dir, Options())
        self.assertEqual(self.rows()[1][1], "失敗")


class CancelApiTest(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        jobs.reset_registry(jobs.JobRegistry(store_path=Path(self.tmp.name) / "jobs.json"))
        self.c = make_client()

    def tearDown(self):
        jobs.reset_registry()
        self.tmp.cleanup()

    def post(self, url, body):
        return self.c.post(url, json=body, headers=auth())

    def get(self, url):
        return self.c.get(url, headers=auth())

    def test_cancel_without_running_job(self):
        res = self.post("/api/convert/cancel", {})
        self.assertEqual(res.status_code, 404)
        self.assertIn("中断できる転記はありません", res.get_json()["error"]["message"])

    def test_cancel_running_conversion(self):
        gate = threading.Event()

        def slow_convert(src, template, out_dir, opts, progress, cancel):
            progress(10, "読み取っています")
            if cancel.wait(5):
                raise jobs.JobCancelled("旧書式ブックの読み取りを中断しました。Excel は閉じました。")
            gate.wait(5)
        book = Path(self.tmp.name) / "7-1-2.xls"
        book.write_bytes(b"x")
        with mock.patch.object(service, "convert", side_effect=slow_convert):
            res = self.post("/api/convert/start", {"source": str(book), "do_text": True, "pitch": 2})
            self.assertEqual(res.status_code, 200, res.get_json())
            res = self.post("/api/convert/cancel", {})
            self.assertEqual(res.status_code, 200, res.get_json())
            self.assertTrue(res.get_json()["job"]["cancel_requested"])
            self.assertTrue(wait_until(lambda: jobs.get_registry().running() is None))
        job = jobs.get_registry().recent()[0]
        self.assertEqual(job.state, jobs.STATE_CANCELLED)
        state = self.get("/api/jobs").get_json()["recent"][0]
        self.assertEqual((state["state_label"], state["state_kind"]), ("中断", "warn"))


if __name__ == "__main__":
    unittest.main()

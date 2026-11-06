"""残った web.lock と、使い回されたプロセス番号(0.2.4)。

ツールは起動時に自分の PID をロックに書く。PC の終了・再起動でロックが残ると、Windows は番号を
使い回すので、**まったく別のプログラムが同じ番号を持つ**ことがある。番号だけで「起動中」と判断すると、
起動も stop.bat も進まなくなる(別のツールで起きた)。ここでは本物の子プロセスを立てて確かめる:

- 起動時刻を書いたロック: PID と起動時刻が両方合うときだけ本人
- 起動時刻の無い前の版のロック: ロックを書いた時刻より後に起動したプロセスは本人ではない
- 本人が残っていて応答しない: 5 秒待ってから終わらせて起動し直す
- stop.bat: 接続できず本人でもなければ、残ったロックを片付ける(関係のないプロセスは終わらせない)
"""
from __future__ import annotations

import subprocess
import sys
import tempfile
import time
import unittest
from pathlib import Path
from unittest import mock

import launch_guard as guard
import process_manager

MODE = "main"


class StaleLockTest(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        patcher = mock.patch.object(guard, "lock_path", lambda mode: Path(self.tmp.name) / f"{mode}.lock")
        patcher.start()
        self.addCleanup(patcher.stop)
        self.procs = []

    def tearDown(self):
        for p in self.procs:
            if p.poll() is None:
                p.kill()
                p.wait()
        self.tmp.cleanup()

    def other_program(self) -> subprocess.Popen:
        """関係のないプログラム(番号を使い回した、と見立てる)。"""
        p = subprocess.Popen([sys.executable, "-c", "import time; time.sleep(60)"])
        self.procs.append(p)
        time.sleep(0.3)
        return p

    def lock(self, pid: int, *, proc_started: float = 0.0, written: float | None = None, port: int = 1) -> None:
        guard.write_lock(guard.LockInfo(app_id="x", mode=MODE, pid=pid, port=port, url="http://127.0.0.1:1/",
                                        started_at=time.time() if written is None else written,
                                        proc_started=proc_started))

    # ---------------------------------------------------------------- 起動時刻を読む
    def test_start_time_is_read(self):
        p = self.other_program()
        started = guard.process_start_epoch(p.pid)
        self.assertIsNotNone(started)
        self.assertLess(abs(started - time.time()), 30)
        self.assertGreater(guard.own_start_epoch(), 0)

    # ---------------------------------------------------------------- 起動
    def test_reused_pid_with_new_lock_is_not_the_owner(self):
        """起動時刻を書いたロック: 同じ番号でも起動時刻が違えば本人ではない → 片付けて普通に起動する。"""
        p = self.other_program()
        self.lock(p.pid, proc_started=time.time() - 3600)
        res = guard.check_existing(MODE)
        self.assertTrue(res.should_start)
        self.assertIsNone(guard.read_lock(MODE))
        self.assertIsNone(p.poll(), "関係のないプログラムを終わらせた")

    def test_reused_pid_with_old_lock_started_after_writing(self):
        """前の版のロック(起動時刻なし): 書いた時刻より後に起動したプロセスは本人ではない。"""
        p = self.other_program()
        self.lock(p.pid, written=time.time() - 3600)
        res = guard.check_existing(MODE)
        self.assertTrue(res.should_start)
        self.assertIsNone(guard.read_lock(MODE))
        self.assertIsNone(p.poll())

    def test_starting_lock_with_reused_pid_does_not_wait(self):
        """起動途中のロック(ポート未決定)が残っていても、20 秒待たずに片付ける。"""
        p = self.other_program()
        self.lock(p.pid, proc_started=time.time() - 3600, port=guard.STARTING_PORT)
        t0 = time.monotonic()
        res = guard.check_existing(MODE)
        self.assertTrue(res.should_start)
        self.assertLess(time.monotonic() - t0, 3)

    def test_owner_alive_but_silent_is_ended_after_wait(self):
        """本人(PID・起動時刻が合う)が残っているのに応答しない → 待ってから終わらせて起動し直す。"""
        p = self.other_program()
        self.lock(p.pid, proc_started=guard.process_start_epoch(p.pid))
        with mock.patch.object(guard, "UNRESPONSIVE_WAIT_SEC", 1.0):
            res = guard.check_existing(MODE)
        self.assertTrue(res.should_start)
        p.wait(timeout=5)
        self.assertIsNotNone(p.poll(), "応答しない本人を終わらせていない")
        self.assertIsNone(guard.read_lock(MODE))

    def test_old_lock_owner_that_is_not_this_app_is_not_ended(self):
        """前の版のロックで、起動時刻では見分けられない(書く前から動いていた)が、このアプリではない → 終わらせない。"""
        p = self.other_program()
        self.lock(p.pid, written=time.time() + 5)
        with mock.patch.object(guard, "UNRESPONSIVE_WAIT_SEC", 1.0):
            res = guard.check_existing(MODE)
        self.assertTrue(res.should_start)
        self.assertIsNone(p.poll())

    # ---------------------------------------------------------------- stop.bat
    def test_stop_cleans_lock_of_reused_pid(self):
        p = self.other_program()
        self.lock(p.pid, proc_started=time.time() - 3600)
        res = process_manager.stop(MODE)
        self.assertTrue(res.stopped)
        self.assertIn("片付けました。Start.vbs で起動できます", res.message)
        self.assertIsNone(guard.read_lock(MODE))
        self.assertIsNone(p.poll(), "stop.bat が関係のないプログラムを終わらせた")

    def test_stop_cleans_old_lock_of_unrelated_program(self):
        p = self.other_program()
        self.lock(p.pid, written=time.time() + 5)              # 起動時刻では見分けられない
        res = process_manager.stop(MODE)
        self.assertTrue(res.stopped)
        self.assertIsNone(guard.read_lock(MODE))
        self.assertIsNone(p.poll())

    def test_stop_with_dead_pid(self):
        p = self.other_program()
        p.kill()
        p.wait()
        self.lock(p.pid, proc_started=time.time() - 10)
        res = process_manager.stop(MODE)
        self.assertTrue(res.stopped)
        self.assertIsNone(guard.read_lock(MODE))


if __name__ == "__main__":
    unittest.main()

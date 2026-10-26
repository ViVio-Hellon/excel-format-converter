"""自動終了の見張り: スリープ復帰・時計のずれ・タブの休止で、使っている最中に落とさないか。

別のツールで「スリープ復帰時の時計のずれやブラウザのタブ休止で問い合わせが止まり、サーバが誤って
終了する」不具合があった。同じ基盤から作ったこのツールも、場面ごとに再現して確かめる。

時計は2つを差し替える:
- mono: `time.monotonic()`。心拍が途切れた長さを測る。Windows ではスリープ中も進む
- wall: `time.time()`(壁時計)。スリープから戻った直後はまだ進みきっておらず、あとで時刻合わせで
  追いつくことがある(= 時計のずれ)
見張りは `tick()` を1回ずつ呼んで進める(2秒ごとの見張りの1回)。
"""
from __future__ import annotations

import unittest

from format_converter import idle_exit
from format_converter.idle_exit import IdleWatch

TICK = idle_exit.TICK_SEC
IDLE = idle_exit.IDLE_SEC
HEART = idle_exit.HEARTBEAT_MS / 1000


class Clocks:
    def __init__(self) -> None:
        self.mono = 1000.0
        self.wall = 1_800_000_000.0

    def advance(self, sec: float, *, wall: float | None = None) -> None:
        """sec 秒すすめる。wall を指定すると壁時計だけ別の量(時計のずれ)。"""
        self.mono += sec
        self.wall += sec if wall is None else wall


class World:
    """見張り1つと、時計と、止められたかどうか。"""

    def __init__(self, busy: bool = False) -> None:
        self.clock = Clocks()
        self.stopped: list[str] = []
        self.busy = busy
        self.watch = IdleWatch(lambda: self.stopped.append("stop"), lambda: self.busy,
                               clock=lambda: self.clock.mono, wall=lambda: self.clock.wall)

    def run(self, seconds: float, *, beat_every: float | None = None, screen: str = "s1") -> None:
        """seconds 秒ぶん見張りを回す。beat_every 秒ごとに画面が心拍を送る(None なら送らない)。"""
        t = 0.0
        next_beat = beat_every
        while t < seconds and not self.stopped:
            self.clock.advance(TICK)
            t += TICK
            if beat_every is not None and t >= next_beat:
                self.watch.beat(screen, visible=True)
                next_beat += beat_every
            self.watch.tick()

    def sleep(self, seconds: float, *, wall: float | None = None) -> None:
        """PC が seconds 秒 眠った(プロセスも画面も止まる)。戻った直後の見張りを1回。"""
        self.clock.advance(seconds, wall=wall)
        self.watch.tick()


class IdleExitScenarios(unittest.TestCase):
    # ---------------------------------------------------------------- ふつうのとき
    def test_visible_tab_with_heartbeats_stays(self):
        w = World()
        w.watch.beat("s1", visible=True)
        w.run(600, beat_every=HEART)
        self.assertEqual(w.stopped, [])

    def test_silence_without_hidden_signal_stops(self):
        """表のまま心拍が途絶えた(ブラウザごと落ちた)なら、90秒で終わる(これは正しい動き)。"""
        w = World()
        w.watch.beat("s1", visible=True)
        w.run(IDLE + 10)
        self.assertEqual(w.stopped, ["stop"])

    def test_closed_tab_stops_after_grace(self):
        w = World()
        w.watch.beat("s1", visible=True)
        w.watch.leaving("s1")
        w.run(idle_exit.GRACE_SEC + 4)
        self.assertEqual(w.stopped, ["stop"])

    def test_busy_never_stops(self):
        w = World(busy=True)
        w.watch.beat("s1", visible=True)
        w.run(IDLE * 5)
        self.assertEqual(w.stopped, [])

    # ---------------------------------------------------------------- タブの休止
    def test_hidden_tab_whose_timers_stop_stays(self):
        """裏に回ったタブ(Chrome の間引き・Edge のスリープ中のタブ)は、心拍が何時間止まっても落とさない。"""
        w = World()
        w.watch.beat("s1", visible=True)
        w.watch.hidden("s1")
        w.run(3 * 3600)
        self.assertEqual(w.stopped, [])

    def test_hidden_tab_then_closed_stops(self):
        w = World()
        w.watch.beat("s1", visible=True)
        w.watch.hidden("s1")
        w.watch.leaving("s1")
        w.run(idle_exit.GRACE_SEC + 4)
        self.assertEqual(w.stopped, ["stop"])

    def test_polling_from_a_hidden_tab_keeps_it_hidden(self):
        """裏のタブからの一覧の取りに来る要求(表か裏かを言わない)で、表に戻したことにしない。"""
        w = World()
        w.watch.beat("s1", visible=True)
        w.watch.hidden("s1")
        w.watch.beat("s1")                       # app/__init__.py の在席の合図(visible は言わない)
        w.run(3600)
        self.assertEqual(w.stopped, [])

    # ---------------------------------------------------------------- スリープ復帰
    def test_sleep_with_clocks_in_step(self):
        """1時間スリープ。戻ってすぐ画面が「戻りました」を送る。"""
        w = World()
        w.watch.beat("s1", visible=True)
        w.run(30, beat_every=HEART)
        w.sleep(3600)
        self.assertEqual(w.stopped, [], "戻った最初の見張りで落ちた")
        w.run(6)
        w.watch.resumed("s1", gap_sec=3600)
        w.run(600, beat_every=HEART)
        self.assertEqual(w.stopped, [])

    def test_sleep_where_wall_clock_lags_behind(self):
        """スリープ復帰時の時計のずれ: 戻った直後の壁時計はまだ 5 秒しか進んでいない(あとで追いつく)。

        monotonic は 1 時間進んでいるので「1時間 心拍が無い」に見える。壁時計だけで
        スリープを見分けていると、画面の最初の心拍より先に落とす。
        """
        w = World()
        w.watch.beat("s1", visible=True)
        w.run(30, beat_every=HEART)
        w.sleep(3600, wall=5)
        self.assertEqual(w.stopped, [], "時計のずれで、戻った最初の見張りで落ちた")
        w.clock.advance(0, wall=3595)            # 時刻合わせで壁時計が追いつく
        w.run(6)
        w.watch.resumed("s1", gap_sec=3600)
        w.run(600, beat_every=HEART)
        self.assertEqual(w.stopped, [])

    def test_sleep_where_monotonic_stops_during_sleep(self):
        """monotonic がスリープ中に進まない環境(Linux など)。壁時計だけが 1 時間進む。"""
        w = World()
        w.watch.beat("s1", visible=True)
        w.run(30, beat_every=HEART)
        w.clock.wall += 3600
        w.watch.tick()
        w.run(6)
        w.watch.resumed("s1", gap_sec=3600)
        w.run(600, beat_every=HEART)
        self.assertEqual(w.stopped, [])

    def test_sleep_then_browser_never_returns(self):
        """スリープから戻ったが、ブラウザはもう居ない(閉じられていた)。待ち直したあとは終わる。"""
        w = World()
        w.watch.beat("s1", visible=True)
        w.sleep(3600)
        w.run(IDLE + 10)
        self.assertEqual(w.stopped, ["stop"])

    def test_hidden_tab_across_sleep(self):
        w = World()
        w.watch.beat("s1", visible=True)
        w.watch.hidden("s1")
        w.sleep(8 * 3600, wall=3)
        w.run(3600)
        self.assertEqual(w.stopped, [])

    # ---------------------------------------------------------------- 時計だけが動く
    def test_wall_clock_set_back(self):
        """壁時計が戻された(時刻合わせ)。落とさず、心拍があれば続く。"""
        w = World()
        w.watch.beat("s1", visible=True)
        w.run(30, beat_every=HEART)
        w.clock.wall -= 3600
        w.run(600, beat_every=HEART)
        self.assertEqual(w.stopped, [])

    def test_wall_clock_jumps_forward_without_sleep(self):
        """壁時計だけが進められた。誤ってスリープとみても、終わるのが少し遅れるだけ。"""
        w = World()
        w.watch.beat("s1", visible=True)
        w.run(30, beat_every=HEART)
        w.clock.wall += 3600
        w.run(600, beat_every=HEART)
        self.assertEqual(w.stopped, [])


if __name__ == "__main__":
    unittest.main()

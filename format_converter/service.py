"""1冊の書式変換を通しで行う(VBA Main_Transfer の全体)。

読む(Excel) → 判定して配置計画を作る(Python) → 原紙のコピーに当てて保存(Excel)。
長い処理(`jobs`)から呼ばれ、進捗を `progress(pct, message)` で伝える。
段ごとの時間を測り(`timing`)、結果と `転記時間.csv` に残す。「中断」は `cancel` で受け取る。
"""
from __future__ import annotations

import datetime
import json
import re
import threading
from dataclasses import asdict, dataclass, field
from pathlib import Path
from typing import Any, Callable, Optional

from . import app_config, config, jobs, timing
from .excel_bridge import runner
from .logging_utils import get_logger
from .tenki.placer import Plan, plan_transfer
from .tenki.rules import Options

log = get_logger("service")

Progress = Callable[[int, str], None]


@dataclass
class ConvertResult:
    ok: bool
    source: str
    output: str = ""
    old_pages: int = 0
    new_pages: int = 0
    details_written: int = 0
    log_rows: list[list[Optional[str]]] = field(default_factory=list)
    shapes_ok: int = 0
    shapes_failed: int = 0
    message: str = ""
    # かかった時間: 合計秒と段ごとの内訳([{label, sec, column}])、1回1行で残す CSV の場所
    total_sec: float = 0.0
    timings: list[dict[str, Any]] = field(default_factory=list)
    timing_csv: str = ""

    def summary(self) -> str:
        """長い処理の一覧に出す1行(VBA の完了 MsgBox と同じ中身 + かかった時間)。"""
        if not self.ok:
            return self.message
        text = f"旧書式 {self.old_pages}ページ → 新書式 {self.new_pages}ページ / 明細 {self.details_written}件"
        if self.shapes_ok or self.shapes_failed:
            text += f" / 写真・図 {self.shapes_ok}個" + (f"(失敗 {self.shapes_failed})" if self.shapes_failed else "")
        if self.timings:                      # 時間を測った転記(0.2.0 から)
            text += f" / {timing.seconds_text(self.total_sec)}"
        return text + f" / {Path(self.output).name}"

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)


_BAD_NAME = re.compile(r'[\\/:*?"<>|]')


def output_path(source: Path, out_dir: Path, now: Optional[datetime.datetime] = None) -> Path:
    """転記結果_<旧ブック名>_yyyymmdd_hhmmss.xlsx(D6)。同名があれば _2, _3 …(VBA のシート名と同じ付け方)。"""
    stamp = (now or datetime.datetime.now()).strftime("%Y%m%d_%H%M%S")
    stem = _BAD_NAME.sub("_", source.stem)
    base = f"{config.OUTPUT_PREFIX}{stem}_{stamp}"
    path = out_dir / f"{base}{config.OUTPUT_SUFFIX}"
    n = 1
    while path.exists():
        n += 1
        path = out_dir / f"{base}_{n}{config.OUTPUT_SUFFIX}"
    return path


def shape_texts(plan: Plan, states: dict[int, str]) -> dict[int, str]:
    """Excel 側で決まった図形の結果 → 転記ログの文言。"""
    out = {}
    for op in plan.ops:
        if op["op"] == "log" and op.get("shape_ref") is not None:
            st = states.get(op["shape_ref"], "ok")
            if st == "copy":
                out[op["shape_ref"]] = op["result_copy_fail"]
            elif st == "paste":
                out[op["shape_ref"]] = op["result_paste_fail"]
    return out


def _fraction(step: str) -> tuple[int, int]:
    """「read sheet 2/7」「plan 300/1200」の 2 と 7。"""
    try:
        i, n = step.rsplit(" ", 1)[1].split("/")
        return int(i), max(1, int(n))
    except (IndexError, ValueError):
        return 0, 1


def _read_steps(progress: Progress) -> Callable[[str], None]:
    """bridge.vbs read の段 → 進み具合(5〜35%)。文言が変わるたびに画面の段が1つ増え、時間が付く。"""
    def on_step(step: str) -> None:
        if step == "start excel":
            progress(5, "Excel を起動しています(読み取り)")
        elif step.startswith("open "):
            progress(8, "旧書式ブックを開いています")
        elif step.startswith(("read sheet ", "skip sheet ")):
            i, n = _fraction(step)
            pct = 10 + int(25 * (i - 1) / n)
            if step.startswith("read"):
                progress(pct, f"シート {i}/{n} を読み取っています")
            else:
                progress(pct, f"シート {i}/{n} は使わないので飛ばしています")
        elif step == "stop excel":
            progress(35, "Excel を閉じています(読み取り)")
    return on_step


def _apply_steps(progress: Progress) -> Callable[[str], None]:
    """bridge.vbs apply の段 → 進み具合(60〜95%)。"""
    opens = [0]

    def on_step(step: str) -> None:
        if step == "start excel":
            progress(60, "Excel を起動しています(書き込み)")
        elif step.startswith("open "):
            opens[0] += 1
            progress(62, "原紙を開いています" if opens[0] == 1 else "旧書式ブックを開いています(写真・図)")
        elif step == "copy template":
            progress(64, "原紙の写しを作っています")
        elif step == "run plan":
            progress(65, "新書式へ書き込んでいます")
        elif step.startswith("plan "):
            i, n = _fraction(step)
            progress(65 + int(25 * i / n), "新書式へ書き込んでいます")
        elif step.startswith("save "):
            progress(92, "保存しています")
        elif step == "stop excel":
            progress(95, "Excel を閉じています(書き込み)")
    return on_step


def _check_cancel(cancel: Optional[threading.Event], where: str) -> None:
    if cancel is not None and cancel.is_set():
        raise jobs.JobCancelled(f"中断しました({where})。")


def convert(source: Path, template: Path, out_dir: Path, options: Options,
            progress: Optional[Progress] = None, cancel: Optional[threading.Event] = None) -> ConvertResult:
    progress = progress or (lambda pct, msg: None)
    timings = timing.Timings()
    outcome = "失敗"
    plan: Optional[Plan] = None
    res: Optional[runner.ApplyResult] = None
    csv_path: Optional[Path] = None
    written = False

    def record() -> Optional[Path]:
        timings.stop()
        shapes = sum(1 for v in res.shapes.values() if v == "ok") if res else 0
        path = timing.write_csv(config.LOG_DIR, timings, outcome=outcome, source=source.name,
                                old_pages=len(plan.pages) if plan else 0, new_pages=plan.new_pages if plan else 0,
                                shapes=shapes, version=app_config.version())
        cols = timings.by_column()
        log.info("時間: %s %s 合計 %.1f秒 / %s", outcome, source.name, timings.total_sec,
                 " ".join(f"{label}={cols[key]:.1f}" for key, label in timing.COLUMNS if cols.get(key)))
        return path

    try:
        _check_cancel(cancel, "読み取りの前")
        progress(2, "旧書式ブックを読み取ります(Excel)")
        book = runner.read_book(source, on_step=_read_steps(progress), cancel=cancel, timings=timings)
        _check_cancel(cancel, "読み取りのあと")
        progress(36, "原紙を確かめています")
        with timings.measure("template"):
            tpl = runner.read_template(template)
        progress(45, "転記先を決めています")
        with timings.measure("plan"):
            plan = plan_transfer(book, tpl, options)
        for line in plan.debug:
            log.debug(line)
        log.info("配置計画: 旧書式 %d ページ → 新書式 %d ページ / 操作 %d", len(plan.pages), plan.new_pages, len(plan.ops))
        out = output_path(source, out_dir)
        _check_cancel(cancel, "書き込みの前")
        progress(58, "新書式へ書き込みます(Excel)")
        need_old = options.do_photo or options.do_shape
        res = runner.apply_plan(plan, template, source if need_old else None, out,
                                on_step=_apply_steps(progress), cancel=cancel, timings=timings)
        for ref, err in res.shape_errors.items():
            log.warning("[図形複製][警告] ref=%s %s", ref, err)
        for w in res.warnings:
            log.warning("[Excel][警告] 転記は続けました: %s", w)
        progress(97, "転記ログをまとめています")
        rows = plan.log.rows(shape_texts(plan, res.shapes))
        outcome = "成功"
        csv_path = record()
        written = True
        result = ConvertResult(
            ok=True, source=str(source), output=str(res.saved or out), old_pages=len(plan.pages),
            new_pages=plan.new_pages, details_written=sum(1 for d in plan.details if d["dest_row"]),
            log_rows=rows, shapes_ok=sum(1 for v in res.shapes.values() if v == "ok"),
            shapes_failed=sum(1 for v in res.shapes.values() if v != "ok"),
            total_sec=round(timings.total_sec, 1), timings=timings.to_list(),
            timing_csv=str(csv_path or ""))
        save_result(result)
        progress(100, "終わりました")
        return result
    except runner.BridgeCancelled as exc:
        outcome = "中断"
        raise jobs.JobCancelled(str(exc)) from None
    except jobs.JobCancelled:
        outcome = "中断"
        raise
    finally:
        if not written:
            record()


# ------------------------------------------------------------------ 結果の控え(画面に出す)
def _result_path() -> Path:
    return config.WORK_DIR / "last_result.json"


def save_result(result: ConvertResult) -> None:
    try:
        config.WORK_DIR.mkdir(parents=True, exist_ok=True)
        _result_path().write_text(json.dumps(result.to_dict(), ensure_ascii=False), encoding="utf-8")
    except OSError:
        log.warning("結果の控えを書けませんでした", exc_info=True)


def load_result() -> Optional[dict[str, Any]]:
    try:
        return json.loads(_result_path().read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return None

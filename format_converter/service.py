"""1冊の書式変換を通しで行う(VBA Main_Transfer の全体)。

読む(Excel) → 判定して配置計画を作る(Python) → 原紙のコピーに当てて保存(Excel)。
長い処理(`jobs`)から呼ばれ、進捗を `progress(pct, message)` で伝える。
"""
from __future__ import annotations

import datetime
import json
import re
from dataclasses import asdict, dataclass, field
from pathlib import Path
from typing import Any, Callable, Optional

from . import config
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

    def summary(self) -> str:
        """長い処理の一覧に出す1行(VBA の完了 MsgBox と同じ中身)。"""
        if not self.ok:
            return self.message
        text = f"旧書式 {self.old_pages}ページ → 新書式 {self.new_pages}ページ / 明細 {self.details_written}件"
        if self.shapes_ok or self.shapes_failed:
            text += f" / 写真・図 {self.shapes_ok}個" + (f"(失敗 {self.shapes_failed})" if self.shapes_failed else "")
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


def convert(source: Path, template: Path, out_dir: Path, options: Options,
            progress: Optional[Progress] = None) -> ConvertResult:
    progress = progress or (lambda pct, msg: None)
    progress(5, "旧書式ブックを読み取り中(Excel)")
    book = runner.read_book(source)
    progress(35, "原紙を確かめています")
    tpl = runner.read_template(template)
    progress(45, "転記先を決めています")
    plan = plan_transfer(book, tpl, options)
    for line in plan.debug:
        log.debug(line)
    log.info("配置計画: 旧書式 %d ページ → 新書式 %d ページ / 操作 %d", len(plan.pages), plan.new_pages, len(plan.ops))
    out = output_path(source, out_dir)
    progress(60, "新書式へ書き込み中(Excel)")
    need_old = options.do_photo or options.do_shape
    res = runner.apply_plan(plan, template, source if need_old else None, out)
    for ref, err in res.shape_errors.items():
        log.warning("[図形複製][警告] ref=%s %s", ref, err)
    for w in res.warnings:
        log.warning("[Excel][警告] 転記は続けました: %s", w)
    progress(95, "転記ログをまとめています")
    rows = plan.log.rows(shape_texts(plan, res.shapes))
    result = ConvertResult(
        ok=True, source=str(source), output=str(res.saved or out), old_pages=len(plan.pages),
        new_pages=plan.new_pages, details_written=sum(1 for d in plan.details if d["dest_row"]),
        log_rows=rows, shapes_ok=sum(1 for v in res.shapes.values() if v == "ok"),
        shapes_failed=sum(1 for v in res.shapes.values() if v != "ok"))
    save_result(result)
    progress(100, "終わりました")
    return result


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

"""1回の転記でどこに何秒かかったか(時間の測定)。

段は2種類:
- Excel ブリッジの段: bridge.vbs が「step <TAB> 段 <TAB> Timer」を出すたびに区切る。秒は VBScript の
  Timer(真夜中からの秒)の差で測る(Python が受け取った時刻ではないので、出力が遅れて届いても狂わない)
- Python の段: 原紙の確認・配置計画など。`measure()` で囲む

結果は画面(結果欄の「かかった時間」)と、ログの置き場所の `formatconverter_転記時間_<PC名>.csv`(1回1行、Excel で開ける)に残す。
失敗・中断したときも、そこまでの時間を残す。
"""
from __future__ import annotations

import csv
import datetime
import time
from contextlib import contextmanager
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Iterator, Optional

from . import config

def csv_name() -> str:
    """`formatconverter_転記時間_<PC名>.csv`(ログの決まり: ツールIDで始め、PC 名を入れる)。"""
    from .trace import pc_name
    return f"{config.TOOL_ID}_転記時間_{pc_name()}.csv"

# CSV の列(1回1行)。段はこのどれかに足し込む
COLUMNS = [
    ("excel_start_read", "Excel起動(読み)"),
    ("open_book", "旧書式を開く"),
    ("read_sheets", "シートの読み取り"),
    ("excel_stop_read", "Excel終了(読み)"),
    ("template", "原紙の確認"),
    ("plan", "配置計画"),
    ("excel_start_apply", "Excel起動(書き)"),
    ("prepare", "原紙を開いて写す"),
    ("write", "書き込み"),
    ("save", "保存"),
    ("excel_stop_apply", "Excel終了(書き)"),
    ("other", "cscriptの起動ほか"),
]
_COLUMN_LABEL = dict(COLUMNS)


@dataclass
class Row:
    column: str          # COLUMNS のキー
    label: str           # 画面に出す段の名前
    sec: float


@dataclass
class Timings:
    started: float = field(default_factory=time.time)
    rows: list[Row] = field(default_factory=list)
    finished: float = 0.0
    # 読み取りの規模(CSV に出す)
    sheets_read: int = 0
    sheets_skipped: int = 0
    cells_read: int = 0

    def add(self, column: str, label: str, sec: float) -> None:
        self.rows.append(Row(column, label, max(0.0, sec)))

    @contextmanager
    def measure(self, column: str, label: str = "") -> Iterator[None]:
        t0 = time.perf_counter()
        try:
            yield
        finally:
            self.add(column, label or _COLUMN_LABEL[column], time.perf_counter() - t0)

    def stop(self) -> None:
        if not self.finished:
            self.finished = time.time()

    @property
    def total_sec(self) -> float:
        return max(0.0, (self.finished or time.time()) - self.started)

    def by_column(self) -> dict[str, float]:
        out = {key: 0.0 for key, _ in COLUMNS}
        for r in self.rows:
            out[r.column] = out.get(r.column, 0.0) + r.sec
        return out

    def to_list(self) -> list[dict[str, Any]]:
        """画面に出す内訳(段の順)。同じ名前の段が続けば1行にまとめる(書き込みの途中経過など)。"""
        out: list[dict[str, Any]] = []
        for r in self.rows:
            if out and out[-1]["label"] == r.label:
                out[-1]["sec"] = round(out[-1]["sec"] + r.sec, 2)
            else:
                out.append({"label": r.label, "sec": round(r.sec, 2), "column": r.column})
        return out


def bridge_rows(run_steps: list[tuple[str, float]], wall_sec: float, phase: str,
                sheet_names: Optional[dict[int, str]] = None) -> list[Row]:
    """bridge.vbs の段([(段, 秒)])を、画面の名前と CSV の列に直す。phase は "read" か "apply"。

    段の秒の合計と cscript 全体の時間の差は「cscript の起動ほか」に入れる。
    """
    names = sheet_names or {}
    rows: list[Row] = []
    opens = 0
    for step, sec in run_steps:
        word = step.split(" ", 1)[0]
        if step == "done":
            continue
        if step.startswith("start ") and step != "start excel":
            rows.append(Row("other", "準備", sec))
        elif step == "start excel":
            rows.append(Row(f"excel_start_{phase}", "Excel の起動", sec))
        elif step == "stop excel":
            rows.append(Row(f"excel_stop_{phase}", "Excel の終了", sec))
        elif word == "open":
            opens += 1
            if phase == "read":
                rows.append(Row("open_book", "旧書式ブックを開く", sec))
            else:
                rows.append(Row("prepare", "原紙を開く" if opens == 1 else "旧書式ブックを開く(写真・図)", sec))
        elif word == "create":
            rows.append(Row("read_sheets", "読み取りの準備", sec))
        elif step.startswith(("read sheet ", "skip sheet ")):
            idx = _sheet_index(step)
            name = names.get(idx, f"{idx}枚目")
            skip = step.startswith("skip")
            rows.append(Row("read_sheets", f"シート「{name}」" + ("(使わないので中身は読まない)" if skip else "を読む"), sec))
        elif step in ("read plan", "copy template"):
            rows.append(Row("prepare", "計画を読む" if step == "read plan" else "原紙を写す", sec))
        elif step == "run plan" or step.startswith("plan "):
            rows.append(Row("write", "新書式へ書き込む", sec))
        elif word == "save":
            rows.append(Row("save", "保存", sec))
        else:
            rows.append(Row("other", step, sec))
    gap = wall_sec - sum(r.sec for r in rows)
    if gap > 0:
        rows.append(Row("other", "cscript の起動・終了ほか", gap))
    return rows


def _sheet_index(step: str) -> int:
    try:
        return int(step.split(" ")[2].split("/")[0])
    except (IndexError, ValueError):
        return 0


def write_csv(folder: Path, timings: Timings, *, outcome: str, source: str, old_pages: int = 0,
              new_pages: int = 0, shapes: int = 0, version: str = "") -> Optional[Path]:
    """`転記時間.csv` に1行足す(無ければ見出しから作る)。書けなくても転記は止めない。"""
    path = folder / csv_name()
    cols = timings.by_column()
    head = ["日時", "結果", "旧書式ブック", "合計秒", *[label for _, label in COLUMNS],
            "読んだシート", "飛ばしたシート", "読んだセル", "旧ページ", "新ページ", "写真・図", "版"]
    row = [datetime.datetime.fromtimestamp(timings.started).strftime("%Y/%m/%d %H:%M:%S"), outcome, source,
           f"{timings.total_sec:.1f}", *[f"{cols.get(key, 0.0):.2f}" for key, _ in COLUMNS],
           timings.sheets_read, timings.sheets_skipped, timings.cells_read, old_pages, new_pages, shapes, version]
    try:
        folder.mkdir(parents=True, exist_ok=True)
        new = not path.exists() or path.stat().st_size == 0
        # utf-8-sig: Excel で開いたときに文字化けしない
        with open(path, "a", encoding="utf-8-sig" if new else "utf-8", newline="") as f:
            w = csv.writer(f)
            if new:
                w.writerow(head)
            w.writerow(row)
        return path
    except OSError:
        return None


def seconds_text(sec: float) -> str:
    """画面に出す秒(1分を超えたら「1分 5.2秒」)。"""
    if sec >= 60:
        m, s = divmod(sec, 60)
        return f"{int(m)}分 {s:.1f}秒"
    return f"{sec:.1f}秒"


"""bridge.vbs の起動と、受け渡しファイルの読み書き。

- `read_book(path)`      旧書式ブック → 格子(`tenki.model.Book`)。Excel を使う
- `write_plan(plan, path)` 配置計画 → bridge.vbs が読む TSV
- `apply_plan(...)`      原紙のコピーに配置計画を当てて .xlsx を保存。Excel を使う
- `read_template(path)`  原紙 .xlsx のセル値(ラベル検証用)。Excel を使わない(標準ライブラリ)
"""
from __future__ import annotations

import os
import shutil
import signal
import subprocess
import sys
import tempfile
import threading
import time
import zipfile
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Callable, Optional

from .. import config
from ..logging_utils import get_logger
from ..timing import Timings, bridge_rows
from ..winpaths import real_path
from ..tenki import rules
from ..tenki.logbook import HEADER
from ..tenki.model import Book, book_from_dict, sheet_from_dict, Sheet
from ..tenki.placer import Plan

log = get_logger("excel_bridge")

BRIDGE_VBS = Path(__file__).resolve().parents[2] / "excel_bridge" / "bridge.vbs"


class BridgeError(RuntimeError):
    """cscript / Excel が動かなかった。文言はそのまま画面に出す。"""


# ------------------------------------------------------------------ cscript
def cscript_path() -> str:
    """`cscript.exe` の場所。Windows 以外では見つからない。"""
    found = shutil.which("cscript") or shutil.which("cscript.exe")
    if found:
        return found
    windir = os.environ.get("WINDIR") or os.environ.get("SystemRoot")
    if windir:
        cand = Path(windir) / "System32" / "cscript.exe"
        if cand.is_file():
            return str(cand)
    raise BridgeError("cscript.exe が見つかりません。書式変換は Excel の入った Windows でだけ動きます。")


def _decode(data: bytes) -> str:
    for enc in ("cp932", "utf-8"):
        try:
            return data.decode(enc).strip()
        except UnicodeDecodeError:
            continue
    return data.decode("utf-8", "replace").strip()


class BridgeCancelled(BridgeError):
    """「中断」で止めた(bridge.vbs は Excel を閉じてから終わる。間に合わなければこちらで止める)。"""


# 中断を頼んでから、bridge.vbs が自分で Excel を閉じて終わるのを待つ秒数。過ぎたら止める
CANCEL_GRACE_SEC = 20.0
EXIT_CANCELLED = 10


@dataclass
class BridgeStep:
    name: str                 # bridge.vbs の段(英語)
    timer: Optional[float]    # その時の VBScript Timer(真夜中からの秒)
    at: float                 # Python が受け取った時刻


@dataclass
class RunOutput:
    """cscript の終わり方と、通った段。結果ファイルが無いときに、画面へ出す手がかりも作る。"""
    returncode: int
    stdout: str
    stderr: str
    step_list: list[BridgeStep] = field(default_factory=list)
    wall_sec: float = 0.0
    excel_pid: Optional[int] = None

    @property
    def steps(self) -> list[str]:
        """bridge.vbs が標準出力に書く「step <TAB> 段階」の段階名(通った順)。"""
        if self.step_list:
            return [s.name for s in self.step_list]
        return [ln.split("\t")[1] for ln in self.stdout.splitlines() if ln.startswith("step\t")]

    def durations(self) -> list[tuple[str, float]]:
        """段ごとの秒。次の段までの Timer の差(真夜中をまたいだら 1 日足す)。"""
        out = []
        for i, st in enumerate(self.step_list):
            if i + 1 >= len(self.step_list):
                out.append((st.name, 0.0))
                break
            nxt = self.step_list[i + 1]
            if st.timer is not None and nxt.timer is not None:
                sec = nxt.timer - st.timer
                if sec < 0:
                    sec += 86400
            else:
                sec = nxt.at - st.at
            out.append((st.name, max(0.0, sec)))
        return out

    def diagnosis(self) -> str:
        """どこまで進んで、cscript が何を言ったか(画面と記録に出す)。"""
        lines = [f"終了コード {self.returncode}"]
        if self.steps:
            lines.append(f"最後に通った段階: {self.steps[-1]}")
        else:
            lines.append("bridge.vbs が1行も動いていません(cscript がスクリプトを実行していません)。"
                         "この PC で VBScript(.vbs)が動くか確かめてください。")
        other = [ln for ln in self.stdout.splitlines()
                 if ln.strip() and not ln.startswith(("step\t", "excel\t"))]
        said = "\n".join([self.stderr.strip(), *other]).strip()
        if said:
            lines.append("cscript の出力: " + said[-800:])
        return "\n".join(lines)


def _pid_of_window(hwnd: int) -> Optional[int]:
    """Excel の窓から、その Excel のプロセス番号(Windows だけ。標準ライブラリの ctypes)。"""
    if os.name != "nt" or not hwnd:
        return None
    try:
        import ctypes
        from ctypes import wintypes
        pid = wintypes.DWORD()
        ctypes.windll.user32.GetWindowThreadProcessId(wintypes.HWND(hwnd), ctypes.byref(pid))
        return int(pid.value) or None
    except Exception:                                       # noqa: BLE001 - 分からなければ止められないだけ
        return None


def _stop(proc: subprocess.Popen, excel_pid: Optional[int]) -> str:
    """cscript と、それが起こした Excel を止める。何をしたかの一言を返す。"""
    try:
        proc.kill()
    except OSError:
        pass
    if not excel_pid:
        return "Excel が残っていたら、タスクマネージャーで終わらせてください。"
    try:
        os.kill(excel_pid, signal.SIGTERM)                  # Windows では TerminateProcess
        return f"Excel(プロセス {excel_pid})を止めました。"
    except OSError as exc:
        return f"Excel(プロセス {excel_pid})を止められませんでした({exc})。タスクマネージャーで終わらせてください。"


def _run(args: list[str], what: str, timeout_sec: float, *,
         on_step: Optional[Callable[[str], None]] = None,
         cancel: Optional[threading.Event] = None, cancel_file: Optional[Path] = None,
         grace_sec: float = CANCEL_GRACE_SEC) -> RunOutput:
    """cscript で bridge.vbs を動かす。段はその場で受け取り(進み具合・時間)、中断と時間切れを見張る。

    中断: `cancel` が立ったら `cancel_file` を作る。bridge.vbs は区切りでそれを見て、Excel を閉じてから
    終了コード 10 で終わる。`grace_sec` 待っても終わらなければ、cscript と Excel を止める。
    時間切れも同じく両方を止める(cscript だけ止めると、見えない Excel がブックを掴んだまま残る)。
    """
    # //E:vbscript: .vbs の関連付けが変えられていても VBScript で動かす
    # //I: 既定が //B(エラーを出さない)に変えられていても、エラーと進み具合を出させる
    cmd = [cscript_path(), "//nologo", "//E:vbscript", "//I", str(BRIDGE_VBS), *args]
    log.info("Excel ブリッジ(%s): %s", what, " ".join(cmd))
    t0 = time.time()
    try:
        proc = subprocess.Popen(cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE, stdin=subprocess.DEVNULL,
                                creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
    except OSError as exc:
        raise BridgeError(f"{what}: cscript を起動できませんでした({exc})。") from None
    out_lines: list[str] = []
    err_chunks: list[bytes] = []
    steps: list[BridgeStep] = []
    excel: dict[str, Optional[int]] = {"pid": None}

    def read_out() -> None:
        for raw in iter(proc.stdout.readline, b""):
            line = _decode(raw)
            out_lines.append(line)
            parts = line.split("\t")
            if parts[0] == "step" and len(parts) >= 2:
                try:
                    timer = float(parts[2]) if len(parts) > 2 and parts[2] else None
                except ValueError:
                    timer = None
                steps.append(BridgeStep(parts[1], timer, time.time()))
                if on_step is not None:
                    try:
                        on_step(parts[1])
                    except Exception:                       # noqa: BLE001 - 進み具合の表示で止めない
                        log.warning("進み具合を伝えられませんでした: %s", parts[1], exc_info=True)
            elif parts[0] == "excel" and len(parts) >= 2:
                try:
                    excel["pid"] = _pid_of_window(int(float(parts[1] or 0)))
                except ValueError:
                    pass

    def read_err() -> None:
        err_chunks.append(proc.stderr.read())

    readers = [threading.Thread(target=read_out, daemon=True), threading.Thread(target=read_err, daemon=True)]
    for t in readers:
        t.start()
    cancel_at: Optional[float] = None
    stopped = ""
    why = ""
    while True:
        try:
            proc.wait(timeout=0.2)
            break
        except subprocess.TimeoutExpired:
            pass
        now = time.time()
        if cancel is not None and cancel.is_set() and cancel_at is None:
            cancel_at = now
            log.info("Excel ブリッジ(%s)に中断を伝えます", what)
            if cancel_file is not None:
                try:
                    cancel_file.write_text("cancel", encoding="ascii")
                except OSError:
                    log.warning("中断の合図を書けませんでした: %s", cancel_file, exc_info=True)
        if cancel_at is not None and now - cancel_at > grace_sec:
            why = "cancel"
        elif now - t0 > timeout_sec:
            why = "timeout"
        if why:
            stopped = _stop(proc, excel["pid"])
            log.warning("Excel ブリッジ(%s)を止めました(%s): %s", what, why, stopped)
            proc.wait()
            break
    for t in readers:
        t.join(timeout=5)
    out = RunOutput(proc.returncode, "\n".join(out_lines), _decode(b"".join(err_chunks)), steps,
                    time.time() - t0, excel["pid"])
    log.info("Excel ブリッジ(%s)の終わり方: %.1f秒 / %s", what, out.wall_sec, out.diagnosis().replace("\n", " / "))
    if why == "timeout":
        raise _with_run(BridgeError(f"{what}が {timeout_sec:.0f} 秒で終わりませんでした。{stopped}\n"
                                    "Excel が確認の窓を出して止まっていなかったか、もう一度試して確かめてください。"), out)
    if cancel_at is not None and (proc.returncode != 0 or why):
        raise _with_run(BridgeCancelled(f"{what}を中断しました。" + (stopped if why else "Excel は閉じました。")), out)
    if proc.returncode != 0:
        hint = {3: "ファイルが見つかりません。", 4: "Excel を起動できませんでした。Excel が入っているか確かめてください。",
                5: "ブックを開けませんでした。ほかの人が開いていないか、壊れていないかを確かめてください。",
                6: f"原紙にシート「{rules.SHEET_TPL}」がありません。",
                9: "Excel ブリッジのスクリプトが途中で止まりました。",
                EXIT_CANCELLED: "中断の合図が残っていました。"}.get(proc.returncode, "")
        raise _with_run(BridgeError(f"{what}に失敗しました(終了コード {proc.returncode})。{hint}\n{out.diagnosis()}"), out)
    return out


def _with_run(exc: BridgeError, run: RunOutput) -> BridgeError:
    """失敗・中断にも、そこまでの段(時間の測定に使う)を持たせる。"""
    exc.run = run                                       # type: ignore[attr-defined]
    return exc


# ------------------------------------------------------------------ 受け渡しの書式
def esc(s: str) -> str:
    return s.replace("\\", "\\\\").replace("\t", "\\t").replace("\r", "\\r").replace("\n", "\\n")


def unesc(s: str) -> str:
    out, i, n = [], 0, len(s)
    while i < n:
        ch = s[i]
        if ch == "\\" and i + 1 < n and s[i + 1] in "tnr\\":
            out.append({"t": "\t", "n": "\n", "r": "\r", "\\": "\\"}[s[i + 1]])
            i += 2
        else:
            out.append(ch)
            i += 1
    return "".join(out)


def _read_text(path: Path) -> str:
    raw = path.read_bytes()
    if raw.startswith(b"\xff\xfe") or raw.startswith(b"\xfe\xff"):
        return raw.decode("utf-16")
    return raw.decode("utf-8-sig")


def _lines(path: Path) -> list[str]:
    """行に切る。`str.splitlines()` は NEL や U+2028 でも切るので使わない。"""
    text = _read_text(path).replace("\r\n", "\n")
    return [ln for ln in text.split("\n") if ln]


def parse_read_output(path: Path, source: str = "") -> dict[str, Any]:
    """bridge.vbs read の出力 → `book_from_dict` が受ける形。"""
    sheets: list[dict[str, Any]] = []
    cur: Optional[dict[str, Any]] = None
    finished = False
    for line in _lines(path):
        p = line.split("\t")
        tag = p[0]
        if tag == "END":
            finished = int(p[1]) == len(sheets)
            continue
        if tag == "S":
            # 9 列目: 中身を読んだか(0 = 隠しシート・使わないシート)。古い bridge.vbs には無い
            cur = {"name": unesc(p[2]), "visible": p[3] == "1", "used": [int(x) for x in p[4:8]],
                   "read": (p[8] == "1") if len(p) > 8 else p[3] == "1",
                   "cells": [], "merges": [], "shapes": []}
            sheets.append(cur)
        elif cur is None:
            raise BridgeError(f"読み取り結果の形が想定と違います: {line[:40]}")
        elif tag == "C":
            bold = None if p[5] == "" else p[5] == "1"
            color = None if p[6] == "" else p[6].upper()
            cur["cells"].append([int(p[1]), int(p[2]), p[3], unesc(p[4]), bold, color])
        elif tag == "M":
            cur["merges"].append([int(x) for x in p[1:5]])
        elif tag == "P":
            cur["shapes"].append({"index": int(p[1]), "name": unesc(p[2]), "type": int(p[3]),
                                  "top": float(p[4]), "left": float(p[5]), "visible": p[6] == "1"})
    if not finished:
        raise BridgeError("旧書式ブックの読み取りが最後まで終わりませんでした(Excel 側で止まりました)。")
    return {"source": source, "sheets": sheets}


def _font_fields(font: Optional[dict[str, Any]]) -> list[str]:
    if not font:
        return ["0", "", ""]
    bold = "" if font.get("bold") is None else ("1" if font["bold"] else "0")
    return ["1", bold, font.get("color") or ""]


def _value_fields(value: Any) -> list[str]:
    if value is None:
        return ["e", ""]
    if isinstance(value, bool):
        return ["s", "True" if value else "False"]
    if isinstance(value, (int, float)):
        return ["n", repr(float(value)) if isinstance(value, float) else str(value)]
    return ["s", esc(str(value))]


def plan_lines(plan: Plan, cancel_file: Optional[Path] = None) -> list[str]:
    """配置計画 → bridge.vbs apply が読む行。cancel_file は中断の合図のファイル(実際の場所で渡す)。"""
    out = ["\t".join(["names", esc(rules.SHEET_OUTPUT_BASE), esc(rules.SHEET_LOG_BASE), esc(rules.SHEET_TPL)]),
           "\t".join(["opt", "keep_system", "1" if plan.log.keep_system_rows else "0"])]
    if cancel_file is not None:
        out.append("\t".join(["cancel", esc(real_path(cancel_file))]))
    out.append("\t".join(["loghead", *[esc(h) for h in HEADER]]))
    for op in plan.ops:
        kind = op["op"]
        if kind == "start":
            clear = op["clear"] or ["", ""]
            out.append("\t".join(["start", str(op["delete_from_row"]), str(clear[0]), str(clear[1])]))
        elif kind == "add_page":
            clear = op["clear"] or ["", ""]
            out.append("\t".join(["page", str(op["page"]), str(op["top"]), str(clear[0]), str(clear[1]),
                                  str(rules.TPL_P2_ROW_FROM), str(rules.TPL_P2_ROW_TO)]))
        elif kind == "write":
            out.append("\t".join(["write", op["cell"], *_value_fields(op["value"]), *_font_fields(op["font"])]))
        elif kind == "page_number":
            out.append("\t".join(["write", op["cell"], *_value_fields(op["value"]), *_font_fields(None)]))
        elif kind in ("unmerge", "merge"):
            out.append("\t".join([kind, op["range"]]))
        elif kind == "shape":
            out.append("\t".join(["shape", str(op["ref"]), esc(op["sheet"]), str(op["index"]), str(op["page_row"]),
                                  repr(float(op["top"])), repr(float(op["left"]))]))
        elif kind == "log":
            ref = "" if op.get("shape_ref") is None else str(op["shape_ref"])
            page_label = f"{op['page']}枚目" if op["page"] > 0 else ""
            placed = f"{op['placed_row']}行目" if op["placed_row"] > 0 else ""
            out.append("\t".join(["log", str(op["page"]), esc(op["name"]), esc(op["result"]), esc(op["position"] or ""),
                                  str(op["placed_row"]), ref, esc(op.get("result_copy_fail", "")),
                                  esc(op.get("result_paste_fail", "")), esc(page_label), esc(placed)]))
        elif kind == "print_area":
            out.append("\t".join(["printarea", op["range"]]))
        else:
            raise ValueError(f"知らない操作: {kind}")
    return out


def write_plan(plan: Plan, path: Path, cancel_file: Optional[Path] = None) -> Path:
    return _write_utf16(path, plan_lines(plan, cancel_file))


def _write_utf16(path: Path, lines: list[str]) -> Path:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_bytes(("\r\n".join(lines) + "\r\n").encode("utf-16"))
    return path


def read_option_lines(cancel_file: Optional[Path] = None) -> list[str]:
    """bridge.vbs read の指定: 使わないシート(rules.sheet_excluded と同じ決まり)と、中断の合図のファイル。"""
    excludes = [e for e in rules.OLD_SHEET_EXCLUDE.split("|") if e]
    out = ["\t".join(["exclude", *[esc(e) for e in excludes]]), "\t".join(["prefix", esc(rules.OLD_SHEET_PREFIX)])]
    if cancel_file is not None:
        out.append("\t".join(["cancel", esc(real_path(cancel_file))]))
    return out


@dataclass
class ApplyResult:
    saved: Optional[Path] = None
    shapes: dict[int, str] = field(default_factory=dict)            # ref → ok / copy / paste
    shape_errors: dict[int, str] = field(default_factory=dict)
    warnings: list[str] = field(default_factory=list)              # 転記は続けたが Excel が断ったこと


def parse_apply_result(path: Path) -> ApplyResult:
    res = ApplyResult()
    for line in _lines(path):
        p = line.split("\t")
        if p[0] == "shape":
            res.shapes[int(p[1])] = p[2]
            if p[2] != "ok":
                res.shape_errors[int(p[1])] = f"{p[3]}: {unesc(p[4])}"
        elif p[0] == "warn":
            res.warnings.append(f"{p[1]}: {p[2]} {unesc(p[3])}")
        elif p[0] == "done":
            res.saved = Path(unesc(p[1]))
    return res


# ------------------------------------------------------------------ Excel を使う2つ
def read_book(path: Path, *, timeout_sec: float = config.BRIDGE_TIMEOUT_SEC,
              on_step: Optional[Callable[[str], None]] = None, cancel: Optional[threading.Event] = None,
              timings: Optional[Timings] = None) -> Book:
    if not path.is_file():
        raise BridgeError(f"アクセス許可がないか、ファイルが存在しないため参照できません。\n{path}")
    config.WORK_DIR.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(dir=config.WORK_DIR, prefix="read_") as tmp:
        out = Path(tmp) / "book.tsv"
        flag = Path(tmp) / "cancel.flag"
        opts = _write_utf16(Path(tmp) / "options.tsv", read_option_lines(flag))
        # cscript には実際の場所を渡す(Store 版 Python の AppData 振り替え。winpaths.py)
        try:
            ran = _run(["read", real_path(path), real_path(out), real_path(opts)], "旧書式ブックの読み取り",
                       timeout_sec, on_step=on_step, cancel=cancel, cancel_file=flag)
        except BridgeError as exc:
            _record(timings, getattr(exc, "run", None), "read", None)
            raise
        data: Optional[dict[str, Any]] = None
        try:
            if not out.is_file():
                raise BridgeError("旧書式ブックの読み取りが、結果を書かずに終わりました。\n" + ran.diagnosis())
            try:
                data = parse_read_output(out, path.name)
            except BridgeError as exc:
                raise BridgeError(f"{exc}\n{ran.diagnosis()}") from None
            _check_read_sheets(data)
        finally:
            _record(timings, ran, "read", data)
        return book_from_dict(data)


def _check_read_sheets(data: dict[str, Any]) -> None:
    """転記に使うシートは、どれも中身まで読めているか(bridge.vbs と Python の決まりの食い違いを見逃さない)。"""
    missing = [s["name"] for s in data["sheets"]
               if s["visible"] and not rules.sheet_excluded(s["name"]) and not s.get("read", True)]
    if missing:
        raise BridgeError("転記に使うシートが読まれていません(Excel ブリッジと決まりが食い違っています): "
                          + "、".join(missing))


def _record(timings: Optional[Timings], ran: Optional[RunOutput], phase: str, data: Optional[dict[str, Any]]) -> None:
    """Excel ブリッジの段の時間を `timings` に足す(失敗・中断でも、通ったところまで)。"""
    if timings is None or ran is None:
        return
    names: dict[int, str] = {}
    if data is not None:
        for i, sh in enumerate(data["sheets"], 1):
            names[i] = sh["name"]
            if sh.get("read", True) and sh["visible"]:
                timings.sheets_read += 1
                r1, c1, r2, c2 = sh["used"]
                timings.cells_read += max(0, r2 - r1 + 1) * max(0, c2 - c1 + 1)
            else:
                timings.sheets_skipped += 1
    for row in bridge_rows(ran.durations(), ran.wall_sec, phase, names):
        timings.rows.append(row)


def apply_plan(plan: Plan, template: Path, old_book: Optional[Path], out_path: Path, *,
               timeout_sec: float = config.BRIDGE_TIMEOUT_SEC,
               on_step: Optional[Callable[[str], None]] = None, cancel: Optional[threading.Event] = None,
               timings: Optional[Timings] = None) -> ApplyResult:
    config.WORK_DIR.mkdir(parents=True, exist_ok=True)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(dir=config.WORK_DIR, prefix="apply_") as tmp:
        flag = Path(tmp) / "cancel.flag"
        plan_file = write_plan(plan, Path(tmp) / "plan.tsv", flag)
        result_file = Path(tmp) / "result.tsv"
        try:
            ran = _run(["apply", real_path(plan_file), real_path(template), real_path(old_book) if old_book else "-",
                        real_path(out_path), real_path(result_file)], "新書式への書き込み", timeout_sec,
                       on_step=on_step, cancel=cancel, cancel_file=flag)
        except BridgeError as exc:
            _record(timings, getattr(exc, "run", None), "apply", None)
            raise
        _record(timings, ran, "apply", None)
        res = parse_apply_result(result_file) if result_file.is_file() else ApplyResult()
    if res.saved is None:
        raise BridgeError("新書式への書き込みが最後まで終わりませんでした。\n" + ran.diagnosis())
    return res


# ------------------------------------------------------------------ 原紙(Excel を使わない)
def _shared_strings_without_ruby(zf: zipfile.ZipFile, ns: str) -> list[str]:
    """共有文字列。ふりがな(<rPh>)は本文ではないので除く。

    vendor の xlsx_reader._shared_strings は <t> をすべてつなぐので、日本語の原紙では
    「分類ＮＯブンルイ」のようにふりがなが混ざる(基盤側の部品は変えずに、ここで読み直す)。
    """
    import xml.etree.ElementTree as ET
    if "xl/sharedStrings.xml" not in zf.namelist():
        return []
    root = ET.fromstring(zf.read("xl/sharedStrings.xml"))
    out = []
    for si in root.findall(ns + "si"):
        parts = []
        t = si.find(ns + "t")
        if t is not None:
            parts.append(t.text or "")
        for r in si.findall(ns + "r"):
            rt = r.find(ns + "t")
            if rt is not None:
                parts.append(rt.text or "")
        out.append("".join(parts))
    return out


def read_template(path: Path, sheet_name: str = rules.SHEET_TPL) -> Sheet:
    """原紙 .xlsx から指定シートのセル値を読む(ラベル検証・画面の確認用)。標準ライブラリだけ。"""
    sys.path.insert(0, str(config.BASE_DIR / "vendor"))
    import xlsx_reader  # noqa: E402  (vendor/)
    import xml.etree.ElementTree as ET
    if not path.is_file():
        raise BridgeError(f"原紙が見つかりません。\n{path}")
    try:
        with zipfile.ZipFile(path) as zf:
            strings = _shared_strings_without_ruby(zf, xlsx_reader._NS_MAIN)
            dates = xlsx_reader._date_styles(zf)
            parts = dict(xlsx_reader._sheet_parts(zf))
            if sheet_name not in parts:
                raise BridgeError(f"原紙にシート「{sheet_name}」がありません。あるシート: {', '.join(parts)}")
            cells = []
            with zf.open(parts[sheet_name]) as fp:
                for _, elem in ET.iterparse(fp, events=("end",)):
                    if elem.tag != xlsx_reader._NS_MAIN + "c":
                        continue
                    ref = elem.get("r") or ""
                    v = xlsx_reader._cell_value(elem, strings, dates)
                    if v is None:
                        continue
                    col = xlsx_reader._col_index(ref) + 1
                    row = int("".join(ch for ch in ref if ch.isdigit()))
                    cells.append([row, col, "s" if isinstance(v, str) else "n", str(v), False, "000000"])
    except zipfile.BadZipFile:
        raise BridgeError(f"原紙を .xlsx として読めません。\n{path}") from None
    last = max([c[0] for c in cells] or [1])
    return sheet_from_dict({"name": sheet_name, "visible": True, "used": [1, 1, last, 17], "cells": cells})

"""書式変換の画面(VBA frmMode)に渡す値と、操作。

- 転記実行(btnRun_Click → Main_Transfer): 長い処理として走らせる。「中断」を受け付ける(VBA には無い)
- 出力の一覧・Excel で開く・フォルダを開く(VBA はマクロブックのシートに出していた)
- 出力の削除(btnDelete_Click → DeleteTransferredSheets、D7: 出力フォルダのファイルを選んで消す)
- 説明書(btnManual_Click → OpenManual)
"""
from __future__ import annotations

import datetime
import os
import re
import uuid
from dataclasses import dataclass
from pathlib import Path
from typing import Any, Optional

from .. import config, jobs, trace
from ..logging_utils import get_logger
from ..tenki import rules
from ..tenki.rules import Options
from ..winpaths import real_path
from . import jobs_view, settings as settings_presenter

log = get_logger("presenters.convert")

SOURCE_SUFFIXES = (".xls", ".xlsx", ".xlsm")
REFUSE_BAD_INPUT = "bad_input"
REFUSE_BUSY = "busy"
REFUSE_NOT_FOUND = "not_found"
JOB_KIND = "convert"


@dataclass
class Result:
    ok: bool
    message: str = ""
    reason: str = ""
    field: str = ""
    job: Optional[dict[str, Any]] = None


# ------------------------------------------------------------------ 画面の値
def outputs(limit: int = 50) -> list[dict[str, Any]]:
    """出力フォルダの転記結果ファイル(新しい順)。"""
    folder = settings_presenter.output_dir()
    try:
        files = [p for p in folder.iterdir()
                 if p.is_file() and p.name.startswith(config.OUTPUT_PREFIX) and p.suffix.lower() == config.OUTPUT_SUFFIX]
    except OSError:
        return []
    files.sort(key=lambda p: p.stat().st_mtime, reverse=True)
    out = []
    for p in files[:limit]:
        st = p.stat()
        out.append({"name": p.name, "size": st.st_size,
                    "time": datetime.datetime.fromtimestamp(st.st_mtime).strftime("%Y/%m/%d %H:%M:%S")})
    return out


def state() -> dict[str, Any]:
    from .. import service
    running = jobs.get_registry().running()
    return {
        "defaults": {"do_text": True, "do_photo": False, "do_shape": False,
                     "pitch": settings_presenter.default_pitch()},
        "pitch_choices": [{"value": i + 1, "label": label} for i, label in enumerate(rules.PITCH_CHOICES)],
        "source_dir": settings_presenter.source_dir(),
        "output_dir": str(settings_presenter.output_dir()),
        "template": str(settings_presenter.template_path()),
        "outputs": outputs(),
        "last": service.load_result(),
        "running": jobs_view.job_dict(running) if running and running.kind == JOB_KIND else None,
        "can_open": os.name == "nt",
        "form_note": "書式：Z512-R01へ1行毎に空けて手直し前提で転記されます。写真と図は元座標の位置で貼り付けます。",
    }


# ------------------------------------------------------------------ 転記実行
def _options(body: dict[str, Any]) -> tuple[Optional[Options], Result]:
    do_text, do_photo, do_shape = (bool(body.get(k)) for k in ("do_text", "do_photo", "do_shape"))
    if not (do_text or do_photo or do_shape):
        return None, Result(False, "転記対象を1つ以上選択してください。", REFUSE_BAD_INPUT, "targets")
    try:
        pitch = int(body.get("pitch", settings_presenter.default_pitch()))
    except (TypeError, ValueError):
        pitch = 0
    if not 1 <= pitch <= len(rules.PITCH_CHOICES):
        return None, Result(False, "行間隔は「空けなし」〜「6行空け」から選んでください。", REFUSE_BAD_INPUT, "pitch")
    return Options(do_text=do_text, do_photo=do_photo, do_shape=do_shape, pitch=pitch), Result(True)


def start(source_text: str, body: dict[str, Any], *, remember_folder: bool = True) -> Result:
    """旧書式ブック(サーバ側のパス)を指定して転記を始める。

    remember_folder: 選んだブックのフォルダを「探し始めるフォルダ」として覚える。
    画面から送られたブック(作業フォルダに置いたもの)では覚えない。
    """
    from .. import service
    opts, res = _options(body)
    if opts is None:
        return res
    text = (source_text or "").strip()
    if not text:
        return Result(False, "旧書式ブックを選んでください。", REFUSE_BAD_INPUT, "source")
    src = config.resolve_dir(text)
    if not src.is_file():
        return Result(False, f"アクセス許可がないか、ファイルが存在しないため参照できません。\n{src}",
                      REFUSE_NOT_FOUND, "source")
    if src.suffix.lower() not in SOURCE_SUFFIXES:
        return Result(False, "旧書式ブックは Excel ブック(.xls / .xlsx / .xlsm)を選んでください。", REFUSE_BAD_INPUT, "source")
    template = settings_presenter.template_path()
    problems = settings_presenter.template_problems(template)
    if problems:
        return Result(False, f"原紙シート[{rules.SHEET_TPL}]のレイアウトが想定と異なります。設定で原紙を確かめてください。\n"
                      + "\n".join(problems), REFUSE_BAD_INPUT, "template")
    out_dir = settings_presenter.output_dir()
    why = settings_presenter._writable(out_dir)
    if why:
        return Result(False, f"出力フォルダに書き込めません: {out_dir}({why})", REFUSE_BAD_INPUT, "output_dir")
    if remember_folder:
        from .. import user_settings
        user_settings.save(config.KEY_SOURCE_DIR, str(src.parent))

    def work(progress, cancel):
        return service.convert(src, template, out_dir, opts, progress, cancel)

    try:
        job = jobs.get_registry().start(JOB_KIND, f"書式変換: {src.name}", work, cancellable=True)
    except jobs.JobBusy as exc:
        return Result(False, f"{exc.running.label}を実行中です。終わってからもう一度押してください。", REFUSE_BUSY)
    trace.event("convert.start", f"転記を始めました: {src}",
                data={"do_text": opts.do_text, "do_photo": opts.do_photo, "do_shape": opts.do_shape, "pitch": opts.pitch})
    return Result(True, f"転記を始めました: {src.name}", job=jobs_view.job_dict(job))


def cancel() -> Result:
    """走っている転記を中断する。Excel ブリッジは区切りで合図を見て、Excel を閉じてから止まる。"""
    job = jobs.get_registry().request_cancel()
    if job is None or job.kind != JOB_KIND:
        return Result(False, "中断できる転記はありません(もう終わったか、まだ始まっていません)。", REFUSE_NOT_FOUND)
    trace.event("convert.cancel", f"中断を受け付けました: {job.label}")
    return Result(True, "中断を受け付けました。Excel を閉じてから止まります。", job=jobs_view.job_dict(job))


_SAFE = re.compile(r'[\\/:*?"<>|]')


UPLOAD_KEEP_SEC = 24 * 3600


def _sweep_uploads(root: Path) -> None:
    """1日より前に送られたブックを片付ける(作業フォルダにたまり続けないように)。"""
    import shutil
    import time
    try:
        for d in root.iterdir():
            if d.is_dir() and time.time() - d.stat().st_mtime > UPLOAD_KEEP_SEC:
                shutil.rmtree(d, ignore_errors=True)
    except OSError:
        pass


def save_upload(filename: str, data: bytes) -> Path:
    """画面から送られた旧書式ブックを作業フォルダに置く(Excel が開けるように)。"""
    name = _SAFE.sub("_", Path(filename or "旧書式.xls").name)
    root = config.WORK_DIR / "uploads"
    if root.is_dir():
        _sweep_uploads(root)
    folder = root / uuid.uuid4().hex[:8]
    folder.mkdir(parents=True, exist_ok=True)
    path = folder / name
    path.write_bytes(data)
    return path


# ------------------------------------------------------------------ 出力
def _output_file(name: str) -> Optional[Path]:
    folder = settings_presenter.output_dir()
    if not name or _SAFE.search(name) or not name.startswith(config.OUTPUT_PREFIX):
        return None
    path = folder / name
    return path if path.is_file() else None


def open_output(name: str) -> Result:
    path = _output_file(name)
    if path is None:
        return Result(False, f"出力ファイルが見つかりません: {name}", REFUSE_NOT_FOUND)
    if os.name != "nt":
        return Result(False, "Excel で開くのは Windows でだけできます。", REFUSE_BAD_INPUT)
    os.startfile(real_path(path))                   # noqa: S606 - 同じ PC のファイルを Excel で開くだけ
    trace.event("convert.open", f"出力を開きました: {path.name}")
    return Result(True, f"{path.name} を開きました。")


def open_folder() -> Result:
    folder = settings_presenter.output_dir()
    if os.name != "nt":
        return Result(False, "フォルダを開くのは Windows でだけできます。", REFUSE_BAD_INPUT)
    folder.mkdir(parents=True, exist_ok=True)
    os.startfile(real_path(folder))                 # noqa: S606 - 同じ PC のフォルダを開くだけ
    return Result(True, "出力フォルダを開きました。")


def delete_outputs(names: list[str]) -> Result:
    """選んだ転記結果ファイルを消す(VBA DeleteTransferredSheets の Web 版、D7)。"""
    targets = [p for p in (_output_file(n) for n in names or []) if p is not None]
    if not targets:
        return Result(False, "削除対象の転記済みファイルはありません。", REFUSE_NOT_FOUND)
    failed = []
    for p in targets:
        try:
            p.unlink()
        except OSError as exc:
            failed.append(f"{p.name}({exc.strerror or exc})")
    trace.event("convert.delete", f"転記済みファイルを {len(targets) - len(failed)} 件削除しました",
                level="WARN" if failed else "INFO", data={"names": [p.name for p in targets], "failed": failed})
    if failed:
        return Result(False, "削除できなかったファイルがあります(Excel で開いていないか確かめてください):\n"
                      + "\n".join(failed), REFUSE_BAD_INPUT)
    return Result(True, f"転記済みファイルを {len(targets)} 件削除しました。")


def open_manual() -> Result:
    """OpenManual: 説明書 HTML を既定のブラウザで開く。無ければ VBA と同じ文言で知らせる。"""
    path = settings_presenter.manual_path()
    if not Path(path).is_file():
        return Result(False, "説明書ファイルが見つかりません。\n"
                      f"パス: {path}\n"
                      "ネットワーク接続やファイルの配置場所を確認してください。", REFUSE_NOT_FOUND)
    if os.name != "nt":
        return Result(False, "説明書を開くのは Windows でだけできます。", REFUSE_BAD_INPUT)
    os.startfile(path)                              # noqa: S606 - 同じ PC で説明書を開くだけ
    return Result(True, "説明書を開きました。")

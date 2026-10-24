"""操作の記録(後から「なぜ?」をたどるための記録)

【なぜ要るか】
これまでの記録(`format_converter_*.log`)は開発者向けの文で、「誰が・どの画面で・何を押して・
何が返り・その前に何があったか」を後から組み立てられなかった。断り(422/409)は
1 行も残らず、思わぬエラーは Flask の中に消えていた。

【何を残すか】1 行 = 1 つの出来事(JSON)。ファイルは `formatconverter/formatconverter_記録_<PC名>_YYYYMMDD.jsonl`。
前の版の場所・名前の記録も読む(`config.legacy_log_dirs`)。0.2.0 までの `記録_<PC名>_日付.jsonl` は db-viewer と同じ
名前の1ファイルだったので、このツールの版が書いた行だけを拾い、消さない。
共有フォルダに置いても PC ごとにファイルが分かれる(同じファイルを取り合わない)。

    t     時刻(ミリ秒まで)        lv    INFO / WARN / ERROR
    ev    出来事の種類(下の表)    msg   画面に出した文言・一言
    rid   記録番号(要求ごと。画面のエラーにも出る)
    sid   画面(タブ)の番号。同じ画面の前後をたどる鍵
    user  ログイン ID          lvl   Level      pc   PC 名     ver   版
    path  画面・操作の URL     method / st(状態) / ms(かかった時間)
    data  中身(直したマスの 前→後、断りの理由コード、送った値の要約 …)
    exc   例外(種類・文言・トレースバック)

    screen         画面を開いた
    request        書く操作・断られた操作(st が 4xx/5xx なら断り・エラー)
    error.server   思わぬエラー(トレースバックつき)
    error.client   ブラウザの中のエラー(JavaScript)
    login.ok / login.ng, cell.save, record.save, master.save / master.delete,
    settings.save, db.open, accdb.convert, export, print, report, job.done / job.failed,
    app.start / app.stop

パスワードなど、名前に pass / token を含む値は「***」にして残す。
**書けなくても業務は止めない。**
"""
from __future__ import annotations

import json
import os
import re
import socket
import threading
import traceback
from datetime import date, datetime, timedelta
from pathlib import Path
from typing import Any, Iterable, Optional

from . import config

_lock = threading.Lock()
PREFIX = f"{config.TOOL_ID}_記録_"
LEGACY_PREFIXES = (f"{config.LEGACY_TOOL_DIR}_記録_",)      # 0.2.1(このツールだけのファイル)
SHARED_LEGACY_PREFIX = "記録_"                               # 0.2.0 まで(db-viewer と同じ名前)
SUFFIX = ".jsonl"
SECRET = re.compile(r"pass|token|secret", re.IGNORECASE)
# 文の中の URL に付いた起動トークン(JavaScript のスタックに画面の URL が出る)
TOKEN_IN_URL = re.compile(r"([?&]t=)[^&\s#:'\"]+")
MAX_TEXT = 400
MAX_ITEMS = 20
# 問題の出来事(「問題だけ」で出すもの)
PROBLEM_LEVELS = ("WARN", "ERROR")


def pc_name() -> str:
    name = os.environ.get("COMPUTERNAME") or socket.gethostname() or "PC"
    return re.sub(r'[\\/:*?"<>|\s]+', "_", name)[:40]


def file_for(day: Optional[date] = None, pc: Optional[str] = None) -> Path:
    return config.LOG_DIR / f"{PREFIX}{pc or pc_name()}_{(day or date.today()):%Y%m%d}{SUFFIX}"


def summarize(value: Any, depth: int = 0) -> Any:
    """送った値などを、記録に残せる大きさに縮める。秘密は伏せる。"""
    if isinstance(value, dict):
        out = {}
        for i, (k, v) in enumerate(value.items()):
            if i >= MAX_ITEMS * 2:
                out["…"] = f"ほか {len(value) - i} 項目"
                break
            out[str(k)] = "***" if SECRET.search(str(k)) else summarize(v, depth + 1)
        return out
    if isinstance(value, (list, tuple)):
        if depth >= 2 or len(value) > MAX_ITEMS:
            head = [summarize(v, depth + 1) for v in list(value)[:3]] if depth < 2 else []
            return {"件数": len(value), "先頭": head} if head else {"件数": len(value)}
        return [summarize(v, depth + 1) for v in value]
    if isinstance(value, str):
        value = TOKEN_IN_URL.sub(r"\1***", value)
        return value if len(value) <= MAX_TEXT else value[:MAX_TEXT] + f"…(全 {len(value)} 字)"
    if value is None or isinstance(value, (bool, int, float)):
        return value
    return summarize(str(value), depth)


def clean_path(text: str) -> str:
    """URL から起動トークン(`t=`)を外す。**記録に鍵を残さない**(共有フォルダに置くこともある)。"""
    text = str(text or "")
    if "?" not in text:
        return text
    head, _, query = text.partition("?")
    kept = [part for part in query.split("&") if part and not part.startswith("t=")]
    return head + ("?" + "&".join(kept) if kept else "")


def mask_by_columns(columns: Optional[list[str]], values: Any) -> Any:
    """列と同じ並びで来た値のうち、秘密の列(名前に pass など。ID 表の PASS)を「***」にする。

    マスタ管理は値を**名前の無い並び**で送るので、`summarize` の名前による伏せ字が効かない。
    列が分からないときは全部伏せる(残さないほうへ倒す)。
    """
    if not isinstance(values, (list, tuple)):
        return values
    if columns is None:
        return ["***"] * len(values)
    return ["***" if i < len(columns) and SECRET.search(str(columns[i])) else v for i, v in enumerate(values)]


def sent_body() -> Any:
    """記録に残す「送った値」。経路が伏せ字にしたもの(`g.trace_sent`)があればそちら。"""
    try:
        from flask import g, request
        if "trace_sent" in g:
            return g.trace_sent
        return request.get_json(silent=True) if request.is_json else None
    except Exception:                                  # noqa: BLE001
        return None


def _context() -> dict[str, Any]:
    """いまの要求(あれば)とログインから分かること。"""
    out: dict[str, Any] = {}
    try:
        from flask import g, has_request_context, request
        if has_request_context():
            out["rid"] = g.get("rid", "")
            out["sid"] = request.headers.get("X-Screen-Id", "") or ""
            out["path"] = clean_path(request.full_path.rstrip("?")) if request.query_string else request.path
            out["method"] = request.method
    except Exception:                                  # noqa: BLE001
        pass
    try:
        from . import auth
        s = auth.current()
        if s is not None:
            out["user"] = s.user_id
            out["lvl"] = s.level
    except Exception:                                  # noqa: BLE001
        pass
    return out


def _version() -> str:
    try:
        from . import app_config
        return app_config.version()
    except Exception:                                  # noqa: BLE001
        return ""


def event(ev: str, msg: str = "", *, level: str = "INFO", data: Any = None,
          exc: Optional[BaseException] = None, **fields: Any) -> dict[str, Any]:
    """出来事を 1 行残す。戻り値は残した中身(試験用)。**例外は出さない。**"""
    rec: dict[str, Any] = {"t": datetime.now().isoformat(timespec="milliseconds"), "lv": level, "ev": ev}
    try:
        rec.update(_context())
        rec.update({k: v for k, v in fields.items() if v is not None})
        rec["pc"] = pc_name()
        rec["ver"] = _version()
        rec["tool"] = config.TOOL_ID
        if msg:
            rec["msg"] = summarize(str(msg))
        if data is not None:
            rec["data"] = summarize(data)
        if exc is not None:
            rec["exc"] = {"type": type(exc).__name__, "msg": summarize(str(exc)),
                          "tb": traceback.format_exception(type(exc), exc, exc.__traceback__)[-30:]}
        line = json.dumps(rec, ensure_ascii=False, default=str)
        path = file_for()
        with _lock:
            path.parent.mkdir(parents=True, exist_ok=True)
            with open(path, "a", encoding="utf-8", newline="\n") as f:
                f.write(line + "\n")
    except Exception:                                  # noqa: BLE001 - 記録のせいで業務を止めない
        pass
    return rec


# ------------------------------------------------------------------
# 読む(設定「記録」の画面)
# ------------------------------------------------------------------
def _name_pattern(prefix: str) -> "re.Pattern[str]":
    return re.compile(rf"^{re.escape(prefix)}(?P<pc>.+)_(?P<day>\d{{8}}){re.escape(SUFFIX)}$")


_NAME = _name_pattern(PREFIX)
_LEGACY_NAMES = [_name_pattern(p) for p in LEGACY_PREFIXES]
_SHARED_LEGACY_NAME = _name_pattern(SHARED_LEGACY_PREFIX)


def _match(path: Path) -> "Optional[re.Match[str]]":
    for pat in (_NAME, *_LEGACY_NAMES, _SHARED_LEGACY_NAME):
        m = pat.match(path.name)
        if m:
            return m
    return None


def pc_of(path: Path) -> str:
    """記録ファイルの名前から PC 名(前の版の名前も)。"""
    m = _match(path)
    return m.group("pc") if m else ""


def _scan(folder: Path, patterns: list, since: str) -> list[Path]:
    out = []
    try:
        for p in folder.iterdir():
            for pat in patterns:
                m = pat.match(p.name)
                if m and m.group("day") >= since:
                    out.append(p)
                    break
    except OSError:
        pass
    return out


def files(days: int = 7, folder: Optional[Path] = None) -> list[Path]:
    """直近 `days` 日の記録ファイル(この PC 以外のものも。共有フォルダに置いたとき)。

    いまの場所(`<出力パス>/formatconverter`)に加えて、前の版の場所・名前のこのツールの記録も返す。
    ほかのツールのフォルダ(dbviewer・nippou …)は見ない。
    """
    since = (date.today() - timedelta(days=max(1, days) - 1)).strftime("%Y%m%d")
    out = _scan(folder or config.LOG_DIR, [_NAME], since)
    if folder is None:
        for d in config.legacy_log_dirs():
            for p in _scan(d, [*_LEGACY_NAMES, _SHARED_LEGACY_NAME], since):
                if p not in out:
                    out.append(p)
    return sorted(out, key=lambda p: p.name)


def _ours(path: Path, rec: dict[str, Any]) -> bool:
    """0.2.0 までの共有の名前のファイル(db-viewer も書いた)では、このツールの版が書いた行だけ。"""
    if not _SHARED_LEGACY_NAME.match(path.name):
        return True
    return rec.get("tool", config.TOOL_ID) == config.TOOL_ID and str(rec.get("ver", "")) in config.LEGACY_SHARED_VERSIONS


def _lines(paths: Iterable[Path]) -> list[dict[str, Any]]:
    out = []
    for p in paths:
        try:
            with open(p, encoding="utf-8", errors="replace") as f:
                for line in f:
                    line = line.strip()
                    if not line:
                        continue
                    try:
                        rec = json.loads(line)
                    except ValueError:
                        continue
                    if isinstance(rec, dict) and _ours(p, rec):
                        out.append(rec)
        except OSError:
            continue
    out.sort(key=lambda r: str(r.get("t", "")))
    return out


def read(days: int = 7, *, only_problems: bool = False, q: str = "", limit: int = 300) -> list[dict[str, Any]]:
    """新しい順。`q` は記録番号・利用者・PC・種類・文言・中身のどれかに含まれる言葉。"""
    recs = _lines(files(days))
    if only_problems:
        recs = [r for r in recs if r.get("lv") in PROBLEM_LEVELS]
    if q:
        words = [w.lower() for w in q.split() if w]
        recs = [r for r in recs
                if all(w in json.dumps(r, ensure_ascii=False).lower() for w in words)]
    return list(reversed(recs))[:max(1, limit)]


def chain(rid: str, *, minutes: int = 15, days: int = 30) -> dict[str, Any]:
    """記録番号の出来事と、その前後(同じ画面・同じ PC の ±minutes 分)。

    「なぜ?」をたどるための並び: いちばん上が古い。どの画面で、何を押し、何が返って、
    その前に何が起きていたか(ほかの端末の書き込みで競合した、など)が一続きで読める。
    """
    recs = _lines(files(days))
    hits = [r for r in recs if r.get("rid") == rid]
    if not hits:
        return {"rid": rid, "found": False, "events": []}
    first = hits[0]
    t0 = datetime.fromisoformat(str(first["t"]))
    lo, hi = t0 - timedelta(minutes=minutes), t0 + timedelta(minutes=minutes)
    sid, pc = first.get("sid") or "", first.get("pc") or ""

    def near(r: dict[str, Any]) -> bool:
        try:
            t = datetime.fromisoformat(str(r.get("t")))
        except ValueError:
            return False
        if not (lo <= t <= hi):
            return False
        if r.get("rid") == rid:
            return True
        if r.get("pc") != pc:
            return False
        # 同じ画面の出来事、画面の無い出来事(長時間処理・起動終了)
        return (sid and r.get("sid") == sid) or not r.get("sid")

    return {"rid": rid, "found": True, "center": first, "events": [r for r in recs if near(r)]}


def cleanup(keep_days: int) -> int:
    """この PC の、このツールの古いログを消す。消した数。

    いまの場所の formatconverter_記録・formatconverter_*.log に加えて、前の版の場所の自分のログ
    (ExcelFormatConverter_記録・ExcelFormatConverter_*.log・format_converter_*.log)も片付ける。
    0.2.0 までの `記録_<PC>_日付.jsonl` は db-viewer と同じファイルなので消さない。ほかのツールのものは見ない。
    """
    if keep_days <= 0:
        return 0
    limit = (date.today() - timedelta(days=keep_days)).strftime("%Y%m%d")
    me = pc_name()
    pc = re.escape(me)
    now = [re.compile(rf"^{re.escape(PREFIX)}{pc}_(\d{{8}}){re.escape(SUFFIX)}$"),
           re.compile(rf"^{re.escape(config.TOOL_ID)}_{pc}_(\d{{8}})\.log$")]
    old = [re.compile(rf"^{re.escape(prefix)}{pc}_(\d{{8}}){re.escape(SUFFIX)}$") for prefix in LEGACY_PREFIXES]
    old += [re.compile(rf"^{re.escape(config.LEGACY_TOOL_DIR)}_{pc}_(\d{{8}})\.log$"),
            re.compile(rf"^format_converter_{pc}_(\d{{8}})\.log$"),
            re.compile(r"^format_converter_(\d{8})\.log$")]
    gone = 0
    for folder, pats in [(config.LOG_DIR, now)] + [(d, old) for d in config.legacy_log_dirs()]:
        try:
            entries = list(folder.iterdir())
        except OSError:
            continue
        for p in entries:
            for pat in pats:
                m = pat.match(p.name)
                if m and m.group(1) < limit:
                    try:
                        p.unlink()
                        gone += 1
                    except OSError:
                        pass
                    break
    return gone

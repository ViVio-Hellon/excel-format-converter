"""設定画面に渡す値と、保存。判断はここで済ませ、画面は並べるだけ(基盤の約束)。

面(タブ): いまの状態 / ファイルと既定 / 記録 / この端末。
VBA では原紙はマクロブックの中、説明書の場所と行間隔の既定はコードの定数だった。
"""
from __future__ import annotations

import os
import platform
import socket
import sys
from datetime import date
from dataclasses import asdict, dataclass, field
from pathlib import Path
from typing import Any, Optional

from .. import app_config, config, logging_utils, trace, user_settings
from ..tenki import rules
from .. import winpaths

OK, WARN, NG, INFO = "ok", "warn", "ng", "info"
LEVEL_LABEL = {OK: "問題なし", WARN: "要確認", NG: "足りません", INFO: "情報"}
_RANK = {INFO: 0, OK: 1, WARN: 2, NG: 3}

TABS: tuple[tuple[str, str], ...] = (
    ("status", "いまの状態"),
    ("files", "ファイルと既定"),
    ("log", "記録"),
    ("terminal", "この端末"),
)
DEFAULT_TAB = "status"
MAX_LOG_KEEP_DAYS = 3650
REFUSE_BAD_INPUT = "bad_input"


@dataclass
class Check:
    label: str
    value: str
    level: str = INFO
    detail: str = ""


@dataclass
class Section:
    title: str
    mark: str
    checks: list[Check] = field(default_factory=list)
    action: Optional[dict[str, str]] = None

    @property
    def level(self) -> str:
        worst = INFO
        for c in self.checks:
            if _RANK[c.level] > _RANK[worst]:
                worst = c.level
        return worst

    @property
    def badge_tone(self) -> str:
        return {NG: "ng", WARN: "warn"}.get(self.level, "ok")

    def label(self) -> str:
        return LEVEL_LABEL[self.level]


@dataclass
class SaveResult:
    ok: bool
    message: str = ""
    reason: str = ""
    field: str = ""


# ------------------------------------------------------------------ いまの設定値
def _text(key: str) -> str:
    return str(user_settings.get(key, "") or "").strip()


def template_path() -> Path:
    t = _text(config.KEY_TEMPLATE)
    return config.resolve_dir(t) if t else config.BUNDLED_TEMPLATE


def output_dir() -> Path:
    t = _text(config.KEY_OUTPUT_DIR)
    return config.resolve_dir(t) if t else config.default_output_dir()


def source_dir() -> str:
    return _text(config.KEY_SOURCE_DIR)


def manual_path() -> str:
    return _text(config.KEY_MANUAL) or config.DEFAULT_MANUAL


def default_pitch() -> int:
    try:
        v = int(user_settings.get(config.KEY_PITCH, rules.DEFAULT_PITCH))
    except (TypeError, ValueError):
        return rules.DEFAULT_PITCH
    return v if 1 <= v <= len(rules.PITCH_CHOICES) else rules.DEFAULT_PITCH


# ------------------------------------------------------------------ 確かめる
def _cscript() -> Optional[str]:
    from ..excel_bridge import runner
    try:
        return runner.cscript_path()
    except runner.BridgeError:
        return None


def _excel_installed() -> Optional[bool]:
    """Excel が登録されているか(Windows のレジストリ)。分からなければ None。"""
    if os.name != "nt":
        return None
    try:
        import winreg
        with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, r"Excel.Application\CLSID"):
            return True
    except OSError:
        return False


def _writable(folder: Path) -> str:
    """書けなければ理由。書ければ ""。"""
    return logging_utils.probe_writable(folder)


def _python() -> tuple[str, str]:
    """(画面に出す値, 説明)。Store 版で AppData が振り替えられていれば、その実際の場所を添える。"""
    value = f"{platform.python_version()}" + ("(Microsoft Store 版)" if winpaths.store_python() else "")
    detail = sys.executable
    moved = winpaths.redirected(config.WORK_DIR)
    if moved:
        detail += (f"。AppData への書き込みは Python 専用の場所に振り替えられています(作業フォルダの実際の場所: {moved})。"
                   "cscript・Excel・エクスプローラーには実際の場所を渡します。")
    return value, detail


def _where(folder: Path) -> str:
    """振り替えられていれば「(実際の場所: …)」。"""
    moved = winpaths.redirected(folder)
    return f"(実際の場所: {moved})" if moved else ""


def checks() -> list[dict[str, Any]]:
    """起動時のログと「いまの状態」の元。{label, ok, detail}。"""
    out = []
    py, py_detail = _python()
    out.append({"label": "Python", "ok": True, "detail": f"{py} {py_detail}"})
    cs = _cscript()
    out.append({"label": "cscript.exe", "ok": bool(cs), "detail": cs or "見つかりません(Windows でだけ動きます)"})
    xl = _excel_installed()
    out.append({"label": "Excel", "ok": xl is not False,
                "detail": {True: "入っています", False: "見つかりません", None: "確かめられません(Windows 以外)"}[xl]})
    problems = template_problems(template_path())
    out.append({"label": "原紙", "ok": not problems, "detail": "; ".join(problems) or str(template_path())})
    why = _writable(output_dir())
    out.append({"label": "出力フォルダ", "ok": not why, "detail": why or f"{output_dir()}{_where(output_dir())}"})
    return out


def template_problems(path: Path) -> list[str]:
    from ..excel_bridge import runner
    from ..tenki.placer import validate_template
    try:
        return validate_template(runner.read_template(path))
    except runner.BridgeError as exc:
        return [str(exc)]


def _status_sections() -> list[Section]:
    tools = Section("Excel を動かす道具", "道")
    py, py_detail = _python()
    tools.checks.append(Check("Python", py, OK, py_detail))
    cs = _cscript()
    tools.checks.append(Check("cscript.exe", "あり" if cs else "なし", OK if cs else NG,
                              cs or "書式変換は Excel の入った Windows でだけ動きます。"))
    xl = _excel_installed()
    tools.checks.append(Check("Excel", {True: "あり", False: "なし", None: "不明"}[xl],
                              {True: OK, False: NG, None: WARN}[xl],
                              "旧書式(.xls)の読み取りと新書式への書き込みに使います。"))
    files = Section("原紙と出力先", "紙", action={"label": "ファイルと既定を直す", "tab": "files"})
    tp = template_path()
    problems = template_problems(tp)
    files.checks.append(Check("原紙", tp.name, NG if problems else OK,
                              ("; ".join(problems)) if problems else f"{tp}(主要ラベル7か所を確認しました)"))
    od = output_dir()
    why = _writable(od)
    files.checks.append(Check("出力フォルダ", str(od), NG if why else OK, why or f"書き込めます{_where(od)}"))
    man = manual_path()
    files.checks.append(Check("説明書", Path(man).name, OK if Path(man).is_file() else WARN,
                              man if Path(man).is_file() else f"見つかりません: {man}"))
    return [tools, files]


def log_state() -> dict[str, Any]:
    """記録の置き場所・残す日数・今日の問題の数(db-viewer と同じ形)。"""
    text = _text(config.KEY_LOG_DIR)
    wanted = logging_utils.resolve_log_dir(text)
    actual = config.LOG_DIR
    why = _writable(actual)
    state = {"level": NG if why else OK, "text": "書けません" if why else "書けます"}
    problem = ""
    if wanted != actual:
        problem = f"設定の場所({wanted})に書けないため、既定の場所に書いています。"
        state = {"level": WARN, "text": "既定の場所に書いています"}
    try:
        keep = max(0, int(user_settings.get(config.KEY_LOG_KEEP_DAYS, config.DEFAULT_LOG_KEEP_DAYS)))
    except (TypeError, ValueError):
        keep = config.DEFAULT_LOG_KEEP_DAYS
    today = trace.read(1, only_problems=True, limit=2000)
    return {"dir": text, "dir_real": str(actual), "dir_default": str(config.DEFAULT_LOG_DIR), "dir_state": state,
            "problem": problem, "keep_days": keep, "pc": trace.pc_name(), "file": trace.file_for().name,
            "text_file": logging_utils.log_path_for(date.today()).name,
            "errors_today": sum(1 for r in today if r.get("lv") == "ERROR"),
            "warns_today": sum(1 for r in today if r.get("lv") == "WARN"), "can_open": os.name == "nt"}


def terminal() -> dict[str, str]:
    return {"pc_name": socket.gethostname(), "user": os.environ.get("USERNAME") or os.environ.get("USER") or "",
            "version": app_config.version_label(), "app_root": str(app_config.APP_ROOT),
            "local_root": str(app_config.local_root()), "log_dir": str(config.LOG_DIR),
            "config_path": str(config.USER_CONFIG_PATH)}


def _real(text: str) -> str:
    return str(config.resolve_dir(text)) if text and config.is_relative_setting(text) else ""


def state() -> dict[str, Any]:
    sections = _status_sections()
    log = log_state()
    badges = {}
    worst = max((s.level for s in sections), key=lambda lv: _RANK[lv])
    if worst in (NG, WARN):
        badges["status"] = {"level": worst, "text": LEVEL_LABEL[worst]}
    if log["errors_today"]:
        badges["log"] = {"level": NG, "text": f"今日のエラー {log['errors_today']}"}
    return {
        "sections": [dict(asdict(s), level=s.level, badge_tone=s.badge_tone, label=s.label()) for s in sections],
        "level_label": LEVEL_LABEL,
        "template": _text(config.KEY_TEMPLATE), "template_real": _real(_text(config.KEY_TEMPLATE)),
        "template_default": str(config.BUNDLED_TEMPLATE),
        "output_dir": _text(config.KEY_OUTPUT_DIR), "output_dir_real": _real(_text(config.KEY_OUTPUT_DIR)),
        "output_dir_default": str(config.default_output_dir()),
        "source_dir": source_dir(), "manual": _text(config.KEY_MANUAL), "manual_default": config.DEFAULT_MANUAL,
        "pitch": default_pitch(), "pitch_choices": list(rules.PITCH_CHOICES),
        "log": log, "terminal": terminal(), "tabs": TABS, "default_tab": DEFAULT_TAB, "tab_badges": badges,
    }


# ------------------------------------------------------------------ 保存
def save(body: dict[str, Any]) -> SaveResult:
    """本文に入っている項目だけを保存する。書けない・読めない場所は保存しない。"""
    if "template" in body:
        text = str(body["template"] or "").strip()
        if text:
            problems = template_problems(config.resolve_dir(text))
            if problems:
                return SaveResult(False, "原紙として使えません: " + "; ".join(problems), REFUSE_BAD_INPUT, "template")
        user_settings.save(config.KEY_TEMPLATE, text)
    if "output_dir" in body:
        text = str(body["output_dir"] or "").strip()
        folder = config.resolve_dir(text) if text else config.default_output_dir()
        why = _writable(folder)
        if why:
            return SaveResult(False, f"出力フォルダに書き込めません: {folder}({why})", REFUSE_BAD_INPUT, "output_dir")
        user_settings.save(config.KEY_OUTPUT_DIR, text)
    if "source_dir" in body:
        user_settings.save(config.KEY_SOURCE_DIR, str(body["source_dir"] or "").strip())
    if "manual" in body:
        user_settings.save(config.KEY_MANUAL, str(body["manual"] or "").strip())
    if "pitch" in body:
        try:
            pitch = int(body["pitch"])
        except (TypeError, ValueError):
            pitch = 0
        if not 1 <= pitch <= len(rules.PITCH_CHOICES):
            return SaveResult(False, "行間隔は「空けなし」〜「6行空け」から選んでください。", REFUSE_BAD_INPUT, "pitch")
        user_settings.save(config.KEY_PITCH, pitch)
    if "log_keep_days" in body:
        try:
            keep = int(body["log_keep_days"])
        except (TypeError, ValueError):
            keep = -1
        if not 0 <= keep <= MAX_LOG_KEEP_DAYS:
            return SaveResult(False, f"残す日数は 0〜{MAX_LOG_KEEP_DAYS} の整数で入れてください(0 = 消さない)。",
                              REFUSE_BAD_INPUT, "log_keep_days")
        user_settings.save(config.KEY_LOG_KEEP_DAYS, keep)
    if "log_dir" in body:
        result = _save_log_dir(str(body["log_dir"] or "").strip())
        if not result.ok:
            return result
    return SaveResult(True, "設定を保存しました。")


def _save_log_dir(text: str) -> SaveResult:
    """記録の置き場所を変える。書けるのを確かめてから(db-viewer と同じ)。"""
    target = logging_utils.resolve_log_dir(text)
    before = config.LOG_DIR
    if target == before:
        user_settings.save(config.KEY_LOG_DIR, text)
        return SaveResult(True)
    why = logging_utils.probe_writable(target)
    if why:
        return SaveResult(False, f"記録の置き場所に書き込めません: {target}({why})", REFUSE_BAD_INPUT, "log_dir")
    trace.event("log.moved", f"記録の置き場所を {target} に移します", data={"from": str(before), "to": str(target)})
    why = logging_utils.set_log_dir(target)
    if why:
        return SaveResult(False, f"記録の置き場所に書き込めません: {target}({why})", REFUSE_BAD_INPUT, "log_dir")
    user_settings.save(config.KEY_LOG_DIR, text)
    trace.event("log.moved", f"記録の置き場所を {before} から移しました", data={"from": str(before), "to": str(target)})
    return SaveResult(True)

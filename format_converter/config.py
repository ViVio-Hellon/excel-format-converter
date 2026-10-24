"""このツールの設定値と、この端末の設定の置き場所。

【VBA との対応】
- 原紙シート「作業標準」はマクロブックに入っていた → 原紙ファイル(.xlsx)を設定で指定する
- `PATH_説明書` & "作業標準転記_説明書.html"(【◇】汎用) → 説明書の場所を設定で指定する
- 転記結果はマクロブックにシートを足して保存は利用者任せ → 出力フォルダに新しいブックを保存(D6)
- frmMode の行間隔の既定「1行空け」 → 既定の行間隔(この端末に保存)

【`app_config.py` との違い】
`app_config.py` はアプリという入れ物の値(ID・ポート・ローカル領域)。ここは業務の値。
"""
from __future__ import annotations

import os
from pathlib import Path
from typing import Optional

from . import app_config

BASE_DIR = Path(__file__).resolve().parent.parent

# ツールID(ログの置き場所と名前の決まり。日報複合ツールに合わせる):
#   <ログの出力パス>/<ツールID>/ に書き、ファイル名は必ず「<ツールID>_」で始めて PC 名を入れる。
#   出力パスを決めていない・届かないときは、この端末のローカルの logs/<ツールID>/ に同じ形で書く。
# ほかのツール(dbviewer・nippou・kanban・inspection …)のフォルダとファイルは読まない・消さない
TOOL_ID = "formatconverter"
# 前の場所・前の名前(移さない・消さない・もう書かない。画面で読む・探す・片付けるときは自分のものを見る)
#   0.1.0〜0.2.0: <出力パス>/記録_<PC>_日付.jsonl(db-viewer と同じ名前の1ファイル)・format_converter_<PC>_日付.log
#   0.2.1      : <出力パス>/ExcelFormatConverter/ExcelFormatConverter_記録_<PC>_日付.jsonl など
LEGACY_TOOL_DIR = "ExcelFormatConverter"
LEGACY_SHARED_VERSIONS = ("0.1.0", "0.1.1", "0.1.2", "0.1.3", "0.1.4", "0.2.0")


def log_dir_for(base: Path) -> Path:
    """ログの出力パス → 実際に書くフォルダ(`<出力パス>/<ツールID>`)。"""
    return Path(base) / TOOL_ID


# この端末のローカルの logs(出力パスを決めていない・届かないときの置き場所の上)。環境変数はこの上を指す
LOCAL_LOG_BASE = Path(os.environ.get("FORMAT_CONVERTER_LOG_DIR", str(app_config.local_dir("logs"))))
LOG_DIR = log_dir_for(LOCAL_LOG_BASE)
DEFAULT_LOG_DIR = LOG_DIR


def legacy_log_dirs() -> list[Path]:
    """前の版がこのツールのログを書いた場所(いまの出力パスと、ローカルの logs の両方)。"""
    out: list[Path] = []
    for base in (LOG_DIR.parent, LOCAL_LOG_BASE):
        for d in (base, base / LEGACY_TOOL_DIR):
            if d not in out and d != LOG_DIR:
                out.append(d)
    return out

# 利用者設定(VBA のレジストリの代替)。**リポジトリの中には置かない**
USER_CONFIG_PATH = Path(os.environ.get(
    "FORMAT_CONVERTER_CONFIG_PATH", str(app_config.local_dir("data") / "user_config.json")))

# 作業用(Excel ブリッジの受け渡しファイル)
WORK_DIR = Path(os.environ.get("FORMAT_CONVERTER_WORK_DIR", str(app_config.local_dir("work"))))

# 同梱の原紙(設定が空のときに使う)
BUNDLED_TEMPLATE = BASE_DIR / "templates_xlsx" / "原紙_作業標準.xlsx"

# 説明書(VBA: PATH_説明書 & "作業標準転記_説明書.html")
DEFAULT_MANUAL = r"\\nlmfangyshrd\各課共有\0130_日軽稲沢\梱包課\AIM\【■】_参照用ファイル\説明書\作業標準転記_説明書.html"

# 出力ファイル名(D6): 転記結果_<旧ブック名>_yyyymmdd_hhmmss.xlsx
OUTPUT_PREFIX = "転記結果_"
OUTPUT_SUFFIX = ".xlsx"

# Excel ブリッジ(cscript)を待つ上限(秒)。旧書式1冊は数秒〜数十秒
BRIDGE_TIMEOUT_SEC = 600

# ------------------------------------------------------------------
# 利用者設定の鍵(`user_settings`)
# ------------------------------------------------------------------
KEY_TEMPLATE = "template_path"        # 原紙 .xlsx(空なら同梱の原紙)
KEY_OUTPUT_DIR = "output_dir"         # 出力フォルダ(空ならローカル領域 output)
KEY_SOURCE_DIR = "source_dir"         # 旧書式ブックを探し始めるフォルダ(参照…の起点)
KEY_MANUAL = "manual_path"            # 説明書 HTML
KEY_PITCH = "step_row_pitch"          # 既定の行間隔(1〜7。2 = 1行空け)
KEY_LOG_KEEP_DAYS = "log_keep_days"   # 記録を残す日数
KEY_LOG_DIR = "log_dir"               # 記録の置き場所(空ならローカル領域)
DEFAULT_LOG_KEEP_DAYS = 90


def is_relative_setting(text: str) -> bool:
    """`\\\\server\\...` や `C:\\...` でなければ相対(アプリのフォルダ基準)。"""
    t = (text or "").strip()
    if not t:
        return False
    if t.startswith(("\\\\", "//")):
        return False
    if len(t) >= 2 and t[1] == ":":
        return False
    return not Path(t).is_absolute()


def resolve_dir(text: str, base: Optional[Path] = None) -> Path:
    """設定の文字列を実際のフォルダに直す。相対はアプリのフォルダ基準。"""
    t = (text or "").strip()
    root = base if base is not None else BASE_DIR
    if not t:
        return root
    if is_relative_setting(t):
        return (root / t).resolve()
    return Path(t)


def default_output_dir() -> Path:
    return app_config.local_dir("output")


def ensure_dirs() -> None:
    """ログと設定と作業の置き場所を作る(既にあれば何もしない)。"""
    LOG_DIR.mkdir(parents=True, exist_ok=True)
    USER_CONFIG_PATH.parent.mkdir(parents=True, exist_ok=True)
    WORK_DIR.mkdir(parents=True, exist_ok=True)

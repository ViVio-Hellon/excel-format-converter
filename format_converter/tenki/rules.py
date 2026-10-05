"""設定値と業務ルール(VBA `modJisTransfer` 冒頭の定数と定義一覧)。

値は VBA と同じ。変えるときは golden テストが落ちることを確かめてから、
docs の「意図した差異」に書くこと。
"""
from __future__ import annotations

from dataclasses import dataclass

# --- ヘッダー項目 (GetHeaderItems) : 項目名, 旧キーワード(|区切り), 新書式の書き込み先
HEADER_ITEMS: tuple[tuple[str, str, str], ...] = (
    ("分類No", "分類ＮＯ|分類Ｎ０|分類NO|分類N0|分類", "B7"),
    ("区分", "区分", "D7"),
    ("工程", "工程", "E7"),
    ("作業名", "作業名", "F7"),
    ("危険度レベル", "危険度レベル", "G7"),
    ("制定", "制定", "J6"),
    ("改定", "改定|改訂", "J7"),
)

# --- 明細ブロック (GetDetailBlocks) : ブロック名, 旧キーワード, 写真対象, 新データ列
DETAIL_BLOCKS: tuple[tuple[str, str, bool, str], ...] = (
    ("作業手順", "作業手順", True, "C"),
    ("急所", "急所|成否", True, "F"),
    ("使用治工具", "使用治工具", True, "G"),
    ("判定基準", "判定基準", True, "H"),
    ("異常処置", "異常処置", True, "J"),
    ("備考", "備考", True, "K"),
)

SHEET_TPL = "作業標準"
SHEET_OUTPUT_BASE = "転記結果"
SHEET_LOG_BASE = "転記ログ"

OLD_SHEET_PREFIX = ""
OLD_SHEET_EXCLUDE = "改訂履歴|RA|危険源分析例|目次|表紙"


def sheet_excluded(name: str) -> bool:
    """GetOldPageSheets の除外: 除外名と一致または前方一致、または決まった頭が付いていない。

    layout.select_page_sheets と、Excel ブリッジの読み取り(使わないシートは中身を読まない)が同じものを使う。
    """
    excludes = [e for e in OLD_SHEET_EXCLUDE.split("|") if e]
    if any(name == e or name.startswith(e) for e in excludes):
        return True
    return bool(OLD_SHEET_PREFIX) and not name.startswith(OLD_SHEET_PREFIX)

TPL_P1_ROW_FROM, TPL_P1_ROW_TO = 1, 29
TPL_P2_ROW_FROM, TPL_P2_ROW_TO = 30, 52
TPL_P1_ROWS = TPL_P1_ROW_TO - TPL_P1_ROW_FROM + 1   # 29
TPL_P2_ROWS = TPL_P2_ROW_TO - TPL_P2_ROW_FROM + 1   # 23

CLEAR_TEMPLATE_DATA = True

DATA_START_ROW_P1, DATA_END_ROW_P1 = 11, 27
DATA_START_ROW_P2, DATA_END_ROW_P2 = 4, 22          # ページブロック内の相対行

NO_COL_NEW = "B"
MAX_TRAILING_ROWS = 10
RESERVE_SLOT_ON_MISS = True

EXTRA_LABEL_KEYWORDS = "課長|組長|作業長|危険度レベル|品証|制定|改定|改訂|区分|工程|作業名|分類|ＮＯ|NO"

AB_NEW_COL_A_FROM, AB_NEW_COL_A_TO = "C", "D"
AB_NEW_COL_B_FROM, AB_NEW_COL_B_TO = "E", "E"

# DetectAbHeaders の除外語(候補文字列を正規化して完全一致なら除外)
AB_EXCLUDE = ("|ＮＯ|NO|作業手順|急所|成否|使用治工具|判定基準|異常処置|備考|"
              "分類No|分類|区分|工程|作業名|危険度レベル|制定|改定|改訂|"
              "課長|組長|作業長|品証|")

# 関数内の局所定数
SEARCH_RANGE = (1, 1, 100, 26)       # A1:Z100(ヘッダー・ブロック見出しの検索範囲)
PAIR_SPAN = 5                         # FindKeywordNormalized の右連結で見る最大セル数
AB_NAME_LEN = (3, 20)                 # 担当名の長さ
COLUMN_SHIFT_RATIO = 2                # 手前列が見出し列の何倍以上ならズレと見るか
FONT_NAME = "Meiryo UI"

# ValidateTemplate が確かめる原紙のラベル
TEMPLATE_LABELS = (("B6", "分類ＮＯ"), ("D6", "区分"), ("E6", "工程"), ("F6", "作業名"),
                   ("I6", "制定"), ("B8", "ＮＯ"), ("C8", "作業手順"))

# 行間隔(frmMode.cmbPitch): 表示名 → STEP_ROW_PITCH
PITCH_CHOICES = ("空けなし", "1行空け", "2行空け", "3行空け", "4行空け", "5行空け", "6行空け")
DEFAULT_PITCH = 2

# Shape.Type (MsoShapeType)
MSO_AUTOSHAPE, MSO_COMMENT, MSO_FREEFORM, MSO_GROUP = 1, 4, 5, 6
MSO_LINE, MSO_LINKED_PICTURE, MSO_PICTURE, MSO_TEXTBOX = 9, 11, 13, 17


@dataclass(frozen=True)
class Options:
    """1回の転記の指定(frmMode の3チェックと行間隔)と、承認済みの直し。

    fix_* と keep_* は VBA と違う結果になる「意図した差異」。False にすると
    VBA と完全に同じ出力になる(golden テストはその形で照合する)。
    """
    do_text: bool = True
    do_photo: bool = False
    do_shape: bool = False
    pitch: int = DEFAULT_PITCH
    # D2: 印刷範囲を最終ページまで広げる(VBA は B1:Q29 に縮んで2ページ目以降が印刷されない)
    fix_print_area: bool = True
    # D2: ページ番号を「全 Nページ中 n」にする(VBA は3ページ目以降も「2ページ中2」)
    fix_page_numbers: bool = True
    # D5: 転記ログの「(システム) n枚目を自動追加」を残す(VBA は次の行に上書きされる)
    keep_system_log: bool = True

    @classmethod
    def vba(cls, **kw) -> "Options":
        """VBA と完全に同じ動き(意図した差異をすべて切る)。"""
        base = dict(fix_print_area=False, fix_page_numbers=False, keep_system_log=False)
        base.update(kw)
        return cls(**base)

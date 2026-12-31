//! 設定値と業務ルール(VBA `modJisTransfer` 冒頭の定数と定義一覧)。
//!
//! 値は VBA と同じ。変えるときは golden の試験が落ちることを確かめてから、
//! docs の「意図した差異」に書くこと。

use super::model::Area;

pub struct HeaderItem {
    pub name: &'static str,
    /// 旧キーワード(|区切り)
    pub keys: &'static str,
    /// 新書式の書き込み先と、その行
    pub dest: &'static str,
    pub dest_row: i64,
}

const fn head(name: &'static str, keys: &'static str, dest: &'static str, dest_row: i64) -> HeaderItem {
    HeaderItem { name, keys, dest, dest_row }
}

/// ヘッダー項目(GetHeaderItems)
pub const HEADER_ITEMS: [HeaderItem; 7] = [
    head("分類No", "分類ＮＯ|分類Ｎ０|分類NO|分類N0|分類", "B7", 7),
    head("区分", "区分", "D7", 7),
    head("工程", "工程", "E7", 7),
    head("作業名", "作業名", "F7", 7),
    head("危険度レベル", "危険度レベル", "G7", 7),
    head("制定", "制定", "J6", 6),
    head("改定", "改定|改訂", "J7", 7),
];

/// 明細ブロック(GetDetailBlocks): ブロック名, 旧キーワード, 新データ列
pub const DETAIL_BLOCKS: [(&str, &str, &str); 6] = [
    ("作業手順", "作業手順", "C"),
    ("急所", "急所|成否", "F"),
    ("使用治工具", "使用治工具", "G"),
    ("判定基準", "判定基準", "H"),
    ("異常処置", "異常処置", "J"),
    ("備考", "備考", "K"),
];

pub const SHEET_TPL: &str = "作業標準";
pub const SHEET_OUTPUT_BASE: &str = "転記結果";
pub const SHEET_LOG_BASE: &str = "転記ログ";

pub const OLD_SHEET_PREFIX: &str = "";
pub const OLD_SHEET_EXCLUDE: [&str; 5] = ["改訂履歴", "RA", "危険源分析例", "目次", "表紙"];

/// GetOldPageSheets の除外: 除外名と一致または前方一致、または決まった頭が付いていない。
/// ページの選別と、Excel ブリッジの読み取り(使わないシートは中身を読まない)が同じものを使う
pub fn sheet_excluded(name: &str) -> bool {
    OLD_SHEET_EXCLUDE.iter().any(|e| name.starts_with(e)) || !name.starts_with(OLD_SHEET_PREFIX)
}

pub const TPL_P1_ROWS: i64 = 29;
pub const TPL_P2_ROW_FROM: i64 = 30;
pub const TPL_P2_ROW_TO: i64 = 52;
pub const TPL_P2_ROWS: i64 = TPL_P2_ROW_TO - TPL_P2_ROW_FROM + 1;

pub const DATA_START_ROW_P1: i64 = 11;
pub const DATA_END_ROW_P1: i64 = 27;
/// ページブロック内の相対行
pub const DATA_START_ROW_P2: i64 = 4;
pub const DATA_END_ROW_P2: i64 = 22;

pub const NO_COL_NEW: &str = "B";
pub const MAX_TRAILING_ROWS: i64 = 10;

pub const EXTRA_LABEL_KEYWORDS: &str = "課長|組長|作業長|危険度レベル|品証|制定|改定|改訂|区分|工程|作業名|分類|ＮＯ|NO";

/// AB 分担の書き込み先(A は C〜D 列を結合、B は E 列)
pub const AB_COL_A: (&str, &str) = ("C", "D");
pub const AB_COL_B: &str = "E";

/// DetectAbHeaders の除外語(候補文字列を正規化して完全一致なら除外)
pub const AB_EXCLUDE: &str = "|ＮＯ|NO|作業手順|急所|成否|使用治工具|判定基準|異常処置|備考|\
分類No|分類|区分|工程|作業名|危険度レベル|制定|改定|改訂|\
課長|組長|作業長|品証|";

/// A1:Z100(ヘッダー・ブロック見出しの検索範囲)
pub const SEARCH_RANGE: Area = (1, 1, 100, 26);
/// FindKeywordNormalized の右連結で見る最大セル数
pub const PAIR_SPAN: i64 = 5;
/// 担当名の長さ
pub const AB_NAME_LEN: (usize, usize) = (3, 20);
/// 手前列が見出し列の何倍以上ならズレと見るか
pub const COLUMN_SHIFT_RATIO: i64 = 2;
pub const FONT_NAME: &str = "Meiryo UI";

/// ValidateTemplate が確かめる原紙のラベル(番地, 行, 列, 文言)
pub const TEMPLATE_LABELS: [(&str, i64, i64, &str); 7] = [
    ("B6", 6, 2, "分類ＮＯ"),
    ("D6", 6, 4, "区分"),
    ("E6", 6, 5, "工程"),
    ("F6", 6, 6, "作業名"),
    ("I6", 6, 9, "制定"),
    ("B8", 8, 2, "ＮＯ"),
    ("C8", 8, 3, "作業手順"),
];

/// 行間隔(frmMode.cmbPitch): 表示名 → STEP_ROW_PITCH
pub const PITCH_CHOICES: [&str; 7] = ["空けなし", "1行空け", "2行空け", "3行空け", "4行空け", "5行空け", "6行空け"];
pub const DEFAULT_PITCH: i64 = 2;

// Shape.Type (MsoShapeType)
pub const MSO_AUTOSHAPE: i64 = 1;
pub const MSO_COMMENT: i64 = 4;
pub const MSO_FREEFORM: i64 = 5;
pub const MSO_GROUP: i64 = 6;
pub const MSO_LINE: i64 = 9;
pub const MSO_LINKED_PICTURE: i64 = 11;
pub const MSO_PICTURE: i64 = 13;
pub const MSO_TEXTBOX: i64 = 17;

/// 1回の転記の指定(frmMode の3チェックと行間隔)と、承認済みの直し。
///
/// fix_* と keep_* は VBA と違う結果になる「意図した差異」。false にすると
/// VBA と完全に同じ出力になる(golden の試験はその形で照合する)。
#[derive(Clone, Copy, Debug)]
pub struct Options {
    pub do_text: bool,
    pub do_photo: bool,
    pub do_shape: bool,
    pub pitch: i64,
    /// D2: 印刷範囲を最終ページまで広げる(VBA は B1:Q29 に縮んで2ページ目以降が印刷されない)
    pub fix_print_area: bool,
    /// D2: ページ番号を「全 Nページ中 n」にする(VBA は3ページ目以降も「2ページ中2」)
    pub fix_page_numbers: bool,
    /// D5: 転記ログの「(システム) n枚目を自動追加」を残す(VBA は次の行に上書きされる)
    pub keep_system_log: bool,
}

impl Default for Options {
    fn default() -> Self {
        Options { do_text: true, do_photo: false, do_shape: false, pitch: DEFAULT_PITCH, fix_print_area: true, fix_page_numbers: true, keep_system_log: true }
    }
}

impl Options {
    /// VBA と完全に同じ動き(意図した差異をすべて切る)
    pub fn vba() -> Options {
        Options { fix_print_area: false, fix_page_numbers: false, keep_system_log: false, ..Default::default() }
    }
}

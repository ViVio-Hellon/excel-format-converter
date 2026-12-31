//! VBA の組み込み関数のうち、結果を左右するものを日本語環境の挙動で再現する。
//!
//! 実出力で確かめたものに ✔:
//! - Trim ✔ 半角・全角スペースを両端から削る(11-3-1 の実出力と一致)
//! - IsNumeric 全角数字・桁区切り・前後空白を数値と見る
//! - IsDate / CDate 「年」を含まない日付表記(yyyy/m/d・yyyy-m-d・m/d)
//! - NormalizeForMatch(VBA 側の自作関数)

use chrono::{Datelike, NaiveDate};
use regex::Regex;
use std::sync::LazyLock;

/// NormalizeForMatch が消す空白系コードポイント
fn is_space_code(ch: char) -> bool {
    matches!(ch as u32, 32 | 12288 | 160 | 8239 | 8288 | 65279 | 9 | 8192..=8202)
}

/// NormalizeForMatch: 空白系の文字だけを 1 文字ずつ除く(それ以外は変えない)
pub fn normalize_for_match(s: &str) -> String {
    s.chars().filter(|c| !is_space_code(*c)).collect()
}

/// VBA Trim(日本語環境): 両端の半角・全角スペースを削る
pub fn trim(s: &str) -> &str {
    s.trim_matches([' ', '\u{3000}'])
}

/// 全角数字 → 半角
pub fn zen_digits_to_han(s: &str) -> String {
    s.chars().map(|c| if ('０'..='９').contains(&c) { char::from_u32(c as u32 - 0xFF10 + 0x30).unwrap() } else { c }).collect()
}

fn z2h(s: &str) -> String {
    zen_digits_to_han(s)
        .chars()
        .map(|c| match c {
            '＋' => '+',
            '－' => '-',
            '．' => '.',
            '，' => ',',
            c => c,
        })
        .collect()
}

static NUM: LazyLock<Regex> = LazyLock::new(|| Regex::new(r"^[+-]?(\d+\.?\d*|\.\d+)([eE][+-]?\d+)?$").unwrap());

fn number_text(s: &str) -> String {
    z2h(trim(s)).replace(',', "")
}

/// IsNumeric(文字列)。空文字は false
pub fn is_numeric(s: &str) -> bool {
    let t = number_text(s);
    !t.is_empty() && NUM.is_match(&t)
}

pub fn to_number(s: &str) -> f64 {
    crate::pyval::parse_float(&number_text(s)).unwrap_or(f64::NAN)
}

static YMD: LazyLock<Regex> = LazyLock::new(|| Regex::new(r"^(\d{4})[/-](\d{1,2})[/-](\d{1,2})(?:\s+\d{1,2}:\d{2}(?::\d{2})?)?$").unwrap());
static MD: LazyLock<Regex> = LazyLock::new(|| Regex::new(r"^(\d{1,2})/(\d{1,2})$").unwrap());

/// CDate。読めなければ None(IsDate が偽)。「年」を含む表記は呼び出し側で避けている
pub fn parse_date(s: &str, today: NaiveDate) -> Option<NaiveDate> {
    let t = z2h(trim(s));
    let int = |x: &str| crate::pyval::parse_int(x).map(|v| v as i64);
    let (y, m, d) = if let Some(c) = YMD.captures(&t) {
        (int(&c[1])?, int(&c[2])?, int(&c[3])?)
    } else if let Some(c) = MD.captures(&t) {
        (today.year() as i64, int(&c[1])?, int(&c[2])?)
    } else {
        return None;
    };
    if y < 1 {
        return None;
    }
    NaiveDate::from_ymd_opt(y as i32, m as u32, d as u32)
}

pub fn is_date(s: &str, today: NaiveDate) -> bool {
    parse_date(s, today).is_some()
}

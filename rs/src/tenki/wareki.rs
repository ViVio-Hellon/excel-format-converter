//! 和暦/混在形式の日付 → 西暦「yyyy年m月d日」(ConvertToSeireki)。

use super::vbafunc::{is_numeric, normalize_for_match, parse_date, to_number, zen_digits_to_han};
use chrono::{Datelike, NaiveDate};

const ERAS: [(&str, i64); 3] = [("平成", 1988), ("令和", 2018), ("昭和", 1925)];
const ERA_LETTERS: [(&str, i64); 3] = [("H", 1988), ("R", 2018), ("S", 1925)];

/// 戻り値は (変換結果, メモ)。変換できなければ元の文字列をそのまま返す。
///
/// VBA のコードどおり:
/// - 「年」を含まず IsDate が真 → CDate して yyyy年m月d日
/// - 平成/令和/昭和・H/R/S(大小文字)・4桁西暦・年号なし(1〜3桁 → すべて平成と推定)
/// - 「日」が無ければ 1日。年 1900〜2100・月 1〜12・日 1〜31 の外は元のまま。暦の妥当性は見ない
/// - 出力は空白もゼロ埋めもしない(例「H19年 9月 18日」→「2007年9月18日」)
pub fn convert_to_seireki(value: &str, today: NaiveDate) -> (String, String) {
    let same = || (value.to_string(), String::new());
    if !value.contains('年') {
        if let Some(d) = parse_date(value, today) {
            return (format!("{}年{}月{}日", d.year(), d.month(), d.day()), "IsDate".into());
        }
    }
    let norm = zen_digits_to_han(&normalize_for_match(value));
    if norm.is_empty() {
        return same();
    }
    let ch: Vec<char> = norm.chars().collect();
    let pos = |c: char| ch.iter().position(|x| *x == c);
    let part = |a: usize, b: usize| ch[a..b].iter().collect::<String>();
    let (Some(py), Some(pm)) = (pos('年'), pos('月')) else { return same() };
    if pm < py {
        return same();
    }
    let head = part(0, py);
    let mut note = String::new();
    let (base, year_text) = if let Some((name, b)) = ERAS.iter().find(|(n, _)| head.starts_with(n)) {
        (*b, head[name.len()..].to_string())
    } else if let Some((_, b)) = ERA_LETTERS.iter().find(|(l, _)| head.chars().next().map(|c| c.to_uppercase().collect::<String>()).as_deref() == Some(*l)) {
        (*b, head.chars().skip(1).collect())
    } else if is_numeric(&head) {
        if head.chars().count() == 4 {
            (0, head)
        } else {
            note = format!("年号なし{head}年 -> 平成と推定");
            (1988, head)
        }
    } else {
        return same();
    };
    if !is_numeric(&year_text) {
        return same();
    }
    let yy = clng(&year_text) + base;
    let month_text = part(py + 1, pm);
    if !is_numeric(&month_text) {
        return same();
    }
    let mm = clng(&month_text);
    let dd = match pos('日') {
        Some(pd) if pd > pm => {
            let day_text = part(pm + 1, pd);
            if !is_numeric(&day_text) {
                return same();
            }
            clng(&day_text)
        }
        _ => 1,
    };
    if !(1900..=2100).contains(&yy) || !(1..=12).contains(&mm) || !(1..=31).contains(&dd) {
        return same();
    }
    (format!("{yy}年{mm}月{dd}日"), note)
}

/// CLng: 小数は銀行丸め
fn clng(s: &str) -> i64 {
    to_number(s).round_ties_even() as i64
}

//! 見出しを探し、隣の値を取る(FindKeywordNormalized / GetAdjacentValue / IsLabelLikeText /
//! IsBlankDatePlaceholder)。

use super::model::{Area, Sheet};
use super::rules;
use super::vbafunc::{normalize_for_match, trim, zen_digits_to_han};
use std::sync::LazyLock;

/// FindKeywordNormalized。
///
/// 範囲を行優先で見て、正規化したセル値にキーワード(|区切り)のどれかが含まれれば単セル一致。
/// 単セル一致しなかったセルは、右に空でないセルが続く限り最大5セルを連結して部分一致を見る。
/// 単セル一致が1件でもあればそれを、無ければ連結一致を使う。複数あれば最も左の列
/// (同じ列なら先に見つかった上の行)。
pub fn find_keyword(sh: &Sheet, area: Area, keys: &str) -> Option<(i64, i64)> {
    let (r1, r2) = (area.0.min(area.2), area.0.max(area.2));
    let (c1, c2) = (area.1.min(area.3), area.1.max(area.3));
    let norm_keys: Vec<String> = keys.split('|').map(normalize_for_match).filter(|k| !k.is_empty()).collect();
    let has = |t: &str| norm_keys.iter().any(|k| t.contains(k.as_str()));
    let mut best_single: Option<(i64, i64)> = None;
    let mut best_join: Option<(i64, i64)> = None;
    let left_of = |best: Option<(i64, i64)>, c: i64| best.is_none_or(|b| c < b.1);
    for r in r1..=r2 {
        for c in c1..=c2 {
            if sh.is_empty(r, c) {
                continue;
            }
            let mut joined = normalize_for_match(sh.text(r, c));
            if has(&joined) {
                if left_of(best_single, c) {
                    best_single = Some((r, c));
                }
                continue;
            }
            for n in 1..=rules::PAIR_SPAN {
                if sh.is_empty(r, c + n) {
                    break;
                }
                joined += &normalize_for_match(sh.text(r, c + n));
            }
            if has(&joined) && left_of(best_join, c) {
                best_join = Some((r, c));
            }
        }
    }
    best_single.or(best_join)
}

static LABEL_KEYS: LazyLock<Vec<String>> = LazyLock::new(|| {
    let mut all: Vec<&str> = vec![];
    for h in &rules::HEADER_ITEMS {
        all.extend(h.keys.split('|'));
    }
    for b in &rules::DETAIL_BLOCKS {
        all.extend(b.1.split('|'));
    }
    all.extend(rules::EXTRA_LABEL_KEYWORDS.split('|'));
    all.into_iter().map(normalize_for_match).filter(|k| k.chars().count() >= 2).collect()
});

/// IsLabelLikeText: 正規化した値が、2文字以上のラベル語のどれかで始まるか
pub fn is_label_like(s: &str) -> bool {
    let n = normalize_for_match(s);
    !n.is_empty() && LABEL_KEYS.iter().any(|k| n.starts_with(k.as_str()))
}

/// IsBlankDatePlaceholder: 「年」と「日」を含み、数字(半角・全角)を1つも含まない
pub fn is_blank_date_placeholder(s: &str) -> bool {
    let n = normalize_for_match(s);
    n.contains('年') && n.contains('日') && !zen_digits_to_han(&n).chars().any(|c| c.is_ascii_digit())
}

/// GetAdjacentValue。戻り値は (値, どこから取ったか)。値が無ければ ("", "なし")。
///
/// 優先順: 右隣 → 真下 → 同一セル切出 → 右下。基準はヒットセルの結合範囲。
/// 右下だけは空文字でも採用する(VBA のとおり。結果は "")。
pub fn adjacent_value(sh: &Sheet, hit: (i64, i64), keys: &str) -> (String, &'static str) {
    let (r, c) = hit;
    let a = sh.merge_area(r, c);
    let at = |rr: i64, cc: i64| {
        let (tr, tc) = sh.top_left(rr, cc);
        trim(sh.text(tr, tc)).to_string()
    };
    let good = |s: &str| !is_label_like(s) && !is_blank_date_placeholder(s);
    let cand = at(a.0, a.3 + 1);
    if !cand.is_empty() && good(&cand) {
        return (cand, "右隣");
    }
    let cand = at(a.2 + 1, a.1);
    if !cand.is_empty() && good(&cand) {
        return (cand, "真下");
    }
    let self_text = trim(sh.text(r, c));
    for key in keys.split('|') {
        if let Some(pos) = self_text.find(key) {
            let work = trim(self_text[pos + key.len()..].trim_start_matches([':', '：', ' ', '\u{3000}']));
            if !work.is_empty() && !is_blank_date_placeholder(work) {
                return (work.to_string(), "同一セル");
            }
            break;
        }
    }
    let cand = at(a.2 + 1, a.3 + 1);
    if good(&cand) {
        return (cand, "右下");
    }
    (String::new(), "なし")
}

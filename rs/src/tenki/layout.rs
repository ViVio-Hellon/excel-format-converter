//! 旧書式シートの読み解き: 対象ページの選別と順序、明細ブロックの列範囲、NO 行、
//! AB 分担、セルの連結(GetOldPageSheets / GetPageNumberFromSheet / DetectBlockRanges /
//! FixColumnShiftForAllBlocks / ScanDetailRows / GetActualLastRow / DetectAbHeaders /
//! JoinCellsText / JoinCellsTextStrict)。

use super::finder::find_keyword;
use super::model::{Area, Book, Sheet};
use super::rules;
use super::vbafunc::{is_date, is_numeric, normalize_for_match, to_number, trim, zen_digits_to_han};
use chrono::NaiveDate;
use std::collections::HashSet;

// ---------------------------------------------------------------- ページ
#[derive(Clone, Copy)]
pub struct PageSheet<'a> {
    pub sheet: &'a Sheet,
    pub page_no: i64,
}

/// GetPageNumberFromSheet:「全○ページ中△ページ」の△。無ければブック内の順番。(番号, 根拠)
pub fn page_number_from_sheet(sh: &Sheet, fallback: i64) -> (i64, String) {
    const MARK: &str = "ページ中";
    if sh.cells.is_empty() {
        return (fallback, "表記なし".into());
    }
    let Some(hit) = find_keyword(sh, sh.used, MARK) else { return (fallback, "表記なし".into()) };
    let shown = sh.text(hit.0, hit.1);
    let text = normalize_for_match(shown);
    let Some(pos) = text.find(MARK) else { return (fallback, format!("「{shown}」は連結一致のみ")) };
    let num: String = text[pos + MARK.len()..]
        .chars()
        .skip_while(|c| !is_digit(*c))
        .take_while(|c| is_digit(*c))
        .collect();
    match zen_digits_to_han(&num).parse::<i64>() {
        Ok(n) => (n, format!("「{shown}」")),
        Err(_) => (fallback, format!("「{shown}」に番号なし")),
    }
}

fn is_digit(c: char) -> bool {
    c.is_ascii_digit() || ('０'..='９').contains(&c)
}

/// GetOldPageSheets: 可視・除外名(一致または前方一致)以外のシートを、ページ番号の昇順に。
/// 並べ替えは VBA と同じ単純選択ソート(同じ番号の並びも VBA と同じになる)。根拠の文も返す
pub fn select_page_sheets(book: &Book) -> Vec<(PageSheet<'_>, String)> {
    let mut pages: Vec<(PageSheet, String)> = vec![];
    for sheet in &book.sheets {
        if !sheet.visible || rules::sheet_excluded(&sheet.name) {
            continue;
        }
        let (page_no, how) = page_number_from_sheet(sheet, pages.len() as i64 + 1);
        pages.push((PageSheet { sheet, page_no }, how));
    }
    for i in 0..pages.len() {
        for j in i + 1..pages.len() {
            if pages[j].0.page_no < pages[i].0.page_no {
                pages.swap(i, j);
            }
        }
    }
    pages
}

// ---------------------------------------------------------------- 明細ブロックの列
#[derive(Clone, Debug)]
pub struct BlockRange {
    pub name: &'static str,
    pub found: bool,
    pub col_from: i64,
    pub col_to: i64,
}

/// DetectBlockRanges(+ FixColumnShiftForAllBlocks)
pub fn detect_block_ranges(sh: &Sheet, debug: &mut Vec<String>) -> Vec<BlockRange> {
    let mut ranges: Vec<BlockRange> = rules::DETAIL_BLOCKS
        .iter()
        .map(|(name, keys, _)| match find_keyword(sh, rules::SEARCH_RANGE, keys) {
            Some(hit) => BlockRange { name, found: true, col_from: hit.1, col_to: 0 },
            None => BlockRange { name, found: false, col_from: 0, col_to: 0 },
        })
        .collect();
    let n = ranges.len();
    // 列の昇順(未検出は末尾)
    for i in 0..n {
        for j in i + 1..n {
            let (a, b) = (&ranges[i], &ranges[j]);
            if b.found && (!a.found || b.col_from < a.col_from) {
                ranges.swap(i, j);
            }
        }
    }
    for i in 0..n {
        if !ranges[i].found {
            continue;
        }
        let from = ranges[i].col_from;
        ranges[i].col_to = match ranges.get(i + 1).filter(|x| x.found) {
            Some(next) if next.col_from > from => next.col_from - 1,
            Some(_) => from,
            None => sh.used.3,
        };
    }
    debug.push(format!("[列検出] シート[{}]", sh.name));
    for x in &ranges {
        debug.push(if x.found { format!("  {} : 列{}-{}", x.name, x.col_from, x.col_to) } else { format!("  {} : 見出し未検出", x.name) });
    }
    fix_column_shift(&mut ranges, sh, debug);
    ranges
}

fn filled(sh: &Sheet, r: i64, c: i64) -> bool {
    !sh.is_empty(r, c) && !trim(sh.text(r, c)).is_empty()
}

/// FixColumnShiftForAllBlocks: 見出し列より1列手前の方がデータが2倍以上多ければ、範囲を手前へ広げる。
///
/// 数えるのは 1行目〜UsedRange の最終行(見出し行も含む)。手前列が別ブロックの終端なら
/// そのブロックから1列譲り受ける。
fn fix_column_shift(ranges: &mut [BlockRange], sh: &Sheet, debug: &mut Vec<String>) {
    for i in 0..ranges.len() {
        if !(ranges[i].found && ranges[i].col_from > 1) {
            continue;
        }
        let ch = ranges[i].col_from;
        let cp = ch - 1;
        let count = |c: i64| (1..=sh.used.2).filter(|r| filled(sh, *r, c)).count() as i64;
        let (cnt_h, cnt_p) = (count(ch), count(cp));
        if !(cnt_p > 0 && cnt_p >= cnt_h * rules::COLUMN_SHIFT_RATIO) {
            continue;
        }
        let head = format!("  [列ズレ補正] {} : 見出し列={ch}(データ{cnt_h}行) より手前列={cp}(データ{cnt_p}行)が濃厚のため", ranges[i].name);
        if let Some(j) = (0..ranges.len()).find(|j| *j != i && ranges[*j].found && ranges[*j].col_to == cp) {
            ranges[j].col_to -= 1;
            debug.push(format!("{head}、{}から1列譲り受け", ranges[j].name));
            ranges[i].col_from = cp;
        } else if i == 0 || !ranges.iter().enumerate().any(|(j, y)| j != i && y.found && y.col_from <= cp && cp <= y.col_to) {
            debug.push(format!("{head}範囲を拡張"));
            ranges[i].col_from = cp;
        }
    }
}

// ---------------------------------------------------------------- NO 行
/// GetActualLastRow: A〜Z 列それぞれの End(xlUp) の最大
pub fn actual_last_row(sh: &Sheet) -> i64 {
    (1..=26).map(|c| sh.column_last_row(c)).max().unwrap_or(1)
}

/// IsNumeric(c.Value) And c.Value > 0 And c.Value = Int(c.Value)
fn positive_integer(sh: &Sheet, r: i64, c: i64) -> bool {
    let Some(cell) = sh.cells.get(&(r, c)) else { return false };
    // 空(IsNumeric は True だが 0)・日付・真偽(True=-1)は当たらない
    if cell.kind != 'n' && !(cell.kind == 's' && is_numeric(&cell.text)) {
        return false;
    }
    let v = to_number(&cell.text);
    v > 0.0 && v == v.trunc()
}

/// A1:B(lastRow) を行優先で見て、正の整数のセルの行番号を並べる(A・B 両方なら2回入る)
pub fn no_rows(sh: &Sheet, last_row: i64) -> Vec<i64> {
    (1..=last_row).flat_map(|r| [(r, 1), (r, 2)]).filter(|(r, c)| positive_integer(sh, *r, *c)).map(|(r, _)| r).collect()
}

// ---------------------------------------------------------------- AB 分担
#[derive(Clone, Debug)]
pub struct AbHeaders {
    pub col_a: i64,
    pub name_a: String,
    pub col_b: i64,
    pub name_b: String,
}

/// DetectAbHeaders: 作業手順の見出しの直下1行に、担当名らしい文字列が2つ以上あれば AB 分担
pub fn detect_ab_headers(sh: &Sheet, col_from: i64, col_to: i64, first_detail_row: i64, today: NaiveDate, debug: &mut Vec<String>) -> Option<AbHeaders> {
    let hit = find_keyword(sh, (1, col_from, first_detail_row - 1, col_to), "作業手順")?;
    let row = hit.0 + 1;
    if row >= first_detail_row {
        return None;
    }
    let (lo, hi) = rules::AB_NAME_LEN;
    let mut cands: Vec<(i64, String)> = vec![];
    for c in col_from..=col_to {
        let s = trim(sh.text(row, c));
        let n = s.chars().count();
        if n >= lo && n <= hi && !is_numeric(s) && !is_date(s, today) && !rules::AB_EXCLUDE.contains(&format!("|{}|", normalize_for_match(s))) {
            cands.push((c, s.to_string()));
        }
    }
    let mut it = cands.into_iter();
    let ((col_a, name_a), (col_b, name_b)) = (it.next()?, it.next()?);
    debug.push(format!("      担当見出し発見(行{row}) : [{name_a}] / [{name_b}]"));
    Some(AbHeaders { col_a, name_a, col_b, name_b })
}

// ---------------------------------------------------------------- 連結
/// JoinCellsText(strict=false) / JoinCellsTextStrict(strict=true)。
///
/// 範囲内の空でないセルを行優先に LF でつなぐ。結合セルは左上で1回だけ数え、
/// 通常は「左上が範囲内」、strict は「結合範囲全体が範囲内」のときだけ採る。
/// 範囲の角が逆でも Excel の Range と同じく正規化する。
pub fn join_cells(sh: &Sheet, area: Area, strict: bool) -> String {
    let (r1, r2) = (area.0.min(area.2), area.0.max(area.2));
    let (c1, c2) = (area.1.min(area.3), area.1.max(area.3));
    let mut out: Vec<&str> = vec![];
    let mut seen: HashSet<(i64, i64)> = HashSet::new();
    for r in r1..=r2 {
        for c in c1..=c2 {
            let s = if sh.is_merged(r, c) {
                let a = sh.merge_area(r, c);
                let inside = if strict { a.0 >= r1 && a.2 <= r2 && a.1 >= c1 && a.3 <= c2 } else { a.0 >= r1 && a.0 <= r2 && a.1 >= c1 && a.1 <= c2 };
                if !inside || !seen.insert((a.0, a.1)) {
                    continue;
                }
                trim(sh.text(a.0, a.1))
            } else if !sh.is_empty(r, c) {
                trim(sh.text(r, c))
            } else {
                continue;
            };
            if !s.is_empty() {
                out.push(s);
            }
        }
    }
    out.join("\n")
}

//! 配置計画を作る(Main_Transfer / CreateOutputSheet / EnsureSpace / ForceAddPage /
//! ScanAndPlace / PlaceHeaderText / ScanDetailRows / PlaceDetailRow / PlaceWorkStepsAB /
//! CopyShapesKeepLayout / ValidateTemplate)。
//!
//! 計画(`Plan.ops`)は、Excel ブリッジが原紙のコピーに対して上から順に行う操作の列。
//! 書体の bold / color が None のときは「変えない」(VBA で Font.Bold / Font.Color が Null)。

use super::finder::{adjacent_value, find_keyword};
use super::layout::{actual_last_row, detect_ab_headers, detect_block_ranges, join_cells, no_rows, select_page_sheets, AbHeaders, BlockRange};
use super::logbook::{LogBook, LogEvent};
use super::model::{Area, Book, Sheet};
use super::rules::{self, HeaderItem, Options};
use super::vbafunc::{normalize_for_match, to_number};
use super::wareki::convert_to_seireki;
use chrono::NaiveDate;

pub fn col_letter(mut c: i64) -> String {
    let mut s = String::new();
    while c > 0 {
        s.insert(0, (b'A' + ((c - 1) % 26) as u8) as char);
        c = (c - 1) / 26;
    }
    s
}

fn a1(r: i64, c: i64) -> String {
    format!("{}{r}", col_letter(c))
}

/// Range.Address(False, False)。1セルなら "B6"、それ以外は "B6:E7"
fn range_address(a: Area) -> String {
    let (r1, r2) = (a.0.min(a.2), a.0.max(a.2));
    let (c1, c2) = (a.1.min(a.3), a.1.max(a.3));
    if (r1, c1) == (r2, c2) {
        a1(r1, c1)
    } else {
        format!("{}:{}", a1(r1, c1), a1(r2, c2))
    }
}

/// GetNewPageStartRow
pub fn page_start_row(p: i64) -> i64 {
    if p <= 1 { 1 } else { rules::TPL_P1_ROWS + (p - 2) * rules::TPL_P2_ROWS + 1 }
}

pub fn page_last_row(p: i64) -> i64 {
    if p <= 1 { rules::TPL_P1_ROWS } else { page_start_row(p) + rules::TPL_P2_ROWS - 1 }
}

#[derive(Clone, Debug, PartialEq)]
pub enum CellValue {
    Text(String),
    Int(i128),
    Float(f64),
    Empty,
}

/// Meiryo UI 固定。太字・色は転記元(結合なら左上)から
#[derive(Clone, Debug, PartialEq)]
pub struct Font {
    pub bold: Option<bool>,
    pub color: Option<String>,
}

#[derive(Clone, Debug)]
pub enum Op {
    /// 原紙の写しの下ごしらえ: この行から下を消し、明細の範囲を空にする
    Start { delete_from_row: i64, clear: (i64, i64) },
    AddPage { page: i64, top: i64, clear: (i64, i64) },
    Write { cell: String, value: CellValue, font: Option<Font> },
    Unmerge(String),
    Merge(String),
    Shape { r#ref: i64, sheet: String, index: i64, page_row: i64, top: f64, left: f64 },
    /// ログ 1 行。図形は、複製できなかったときに Excel 側で差し替える文言も持つ
    Log { event: LogEvent, copy_fail: String, paste_fail: String },
    PrintArea(String),
}

/// ApplySourceFont
fn source_font(sh: &Sheet, r: i64, c: i64) -> Font {
    let (tr, tc) = sh.top_left(r, c);
    let cell = sh.cell(tr, tc);
    Font { bold: cell.bold, color: cell.color }
}

/// ValidateTemplate。欠けているラベルの説明を返す(空なら正常)
pub fn validate_template(tpl: &Sheet) -> Vec<String> {
    rules::TEMPLATE_LABELS
        .iter()
        .filter_map(|(addr, row, col, expected)| {
            let actual = normalize_for_match(tpl.text(*row, *col));
            (!actual.contains(&normalize_for_match(expected))).then(|| format!("{addr} に[{expected}]が見つかりません(実際=[{actual}])"))
        })
        .collect()
}

fn shape_type_name(t: i64) -> String {
    match t {
        rules::MSO_PICTURE | rules::MSO_LINKED_PICTURE => "画像".into(),
        rules::MSO_AUTOSHAPE => "オートシェイプ".into(),
        rules::MSO_FREEFORM => "フリーフォーム".into(),
        rules::MSO_GROUP => "グループ".into(),
        rules::MSO_TEXTBOX => "テキストボックス".into(),
        rules::MSO_LINE => "線".into(),
        t => format!("図形(種別{t})"),
    }
}

/// 旧書式の対象ページ(順序・根拠)
#[derive(Clone, Debug)]
pub struct PageInfo {
    pub sheet: String,
    pub page_no: i64,
    pub how: String,
}

#[derive(Clone, Debug, Default)]
pub struct Plan {
    pub pages: Vec<PageInfo>,
    pub ops: Vec<Op>,
    pub log: LogBook,
    pub debug: Vec<String>,
    pub new_pages: i64,
    /// 新書式に書いた明細の数
    pub details_written: i64,
}

struct Placer {
    opt: Options,
    today: NaiveDate,
    plan: Plan,
    page: i64,
    cur: i64,
    end: i64,
    shape_ref: i64,
}

impl Placer {
    fn new(opt: Options, today: NaiveDate) -> Placer {
        let log = LogBook { keep_system_rows: opt.keep_system_log, events: vec![] };
        Placer { opt, today, plan: Plan { log, ..Default::default() }, page: 1, cur: rules::DATA_START_ROW_P1, end: rules::DATA_END_ROW_P1, shape_ref: 0 }
    }

    fn debug(&mut self, text: String) {
        self.plan.debug.push(text);
    }

    /// WriteLog。ログの出来事を控え、同じ順番で Excel 側でも書けるよう操作の列にも入れる
    fn log(&mut self, page: i64, name: &str, result: &str, position: &str, placed_row: i64) {
        self.log_event(
            LogEvent { page, name: name.into(), result: result.into(), position: position.into(), placed_row, shape_ref: None },
            String::new(),
            String::new(),
        );
    }

    fn log_event(&mut self, event: LogEvent, copy_fail: String, paste_fail: String) {
        self.plan.log.events.push(event.clone());
        self.plan.ops.push(Op::Log { event, copy_fail, paste_fail });
    }

    // ---------------- 出力シート
    fn add_page(&mut self, force: bool) {
        let top = page_start_row(self.page + 1);
        self.page += 1;
        self.cur = top + rules::DATA_START_ROW_P2 - 1;
        self.end = top + rules::DATA_END_ROW_P2 - 1;
        let (page, cur, end) = (self.page, self.cur, self.end);
        self.plan.ops.push(Op::AddPage { page, top, clear: (cur, end) });
        if force {
            self.debug(format!("[ページ追加(図形用)] {page}枚目"));
        } else {
            self.debug(format!("[ページ追加] {page}枚目 : 貼付先={top} / 新カーソル={cur} / 新データ終端={end}"));
            self.log(0, "(システム)", &format!("{page}枚目を自動追加"), "", cur);
        }
    }

    fn ensure_space(&mut self) {
        if self.cur > self.end {
            self.add_page(false);
        }
    }

    fn write(&mut self, cell: String, value: CellValue, font: Option<Font>) {
        self.plan.ops.push(Op::Write { cell, value, font });
    }

    // ---------------- 1シート
    fn scan_and_place(&mut self, sh: &Sheet, old_p: i64) {
        if self.opt.do_text {
            if old_p == 1 {
                for item in &rules::HEADER_ITEMS {
                    self.place_header(sh, item, old_p);
                }
            }
            self.scan_detail_rows(sh, old_p);
        }
        if self.opt.do_photo || self.opt.do_shape {
            self.copy_shapes(sh, old_p);
        }
    }

    fn place_header(&mut self, sh: &Sheet, item: &HeaderItem, old_p: i64) {
        let name = item.name;
        let Some(hit) = find_keyword(sh, rules::SEARCH_RANGE, item.keys) else {
            self.debug(format!("[ヘッダー] {name} : 旧書式で未検出のためスキップ"));
            self.log(old_p, name, "未検出のためスキップ", "", 0);
            return;
        };
        let (raw, _) = adjacent_value(sh, hit, item.keys);
        let pos = format!("{}!{}", sh.name, a1(hit.0, hit.1));
        if raw.is_empty() {
            self.debug(format!("[ヘッダー] {name} : キーワードは有るがデータ空欄"));
            self.log(old_p, name, "キーワードは有るがデータ空欄", &pos, 0);
            return;
        }
        let mut value = raw.clone();
        if name == "制定" || name == "改定" {
            let (v, note) = convert_to_seireki(&raw, self.today);
            value = v;
            if value != raw {
                self.debug(format!("[西暦変換] {name} : [{raw}] -> [{value}]"));
            }
            if note.starts_with("年号なし") {
                self.debug(format!("[西暦変換/推定] {note} : [{raw}] -> {value}"));
            }
        }
        self.write(item.dest.into(), CellValue::Text(value.clone()), Some(source_font(sh, hit.0, hit.1)));
        self.debug(format!("[ヘッダー転記OK] {name} : 値=[{value}] -> {}", item.dest));
        self.log(old_p, name, "転記成功", &pos, item.dest_row);
    }

    fn scan_detail_rows(&mut self, sh: &Sheet, old_p: i64) {
        let ranges = detect_block_ranges(sh, &mut self.plan.debug);
        let last = actual_last_row(sh);
        let nos = no_rows(sh, last);
        self.debug(format!("[NO列検出] シート[{}] 明細件数={}", sh.name, nos.len()));
        if nos.is_empty() {
            self.log(old_p, "(明細)", "NO列が検出できず明細スキャンをスキップ", &sh.name, 0);
            return;
        }
        let ab = ranges
            .iter()
            .find(|x| x.name == "作業手順" && x.found)
            .and_then(|x| detect_ab_headers(sh, x.col_from, x.col_to, nos[0], self.today, &mut self.plan.debug));
        self.debug(format!("[AB分担判定(シート単位)] {} : {}", sh.name, if ab.is_some() { "True" } else { "False" }));
        for (i, &row_from) in nos.iter().enumerate() {
            let row_to = match nos.get(i + 1) {
                Some(next) => next - 1,
                None => (row_from + rules::MAX_TRAILING_ROWS - 1).min(last),
            };
            self.place_detail_row(sh, &ranges, row_from, row_to.max(row_from), old_p, ab.as_ref());
        }
    }

    fn place_detail_row(&mut self, sh: &Sheet, ranges: &[BlockRange], row_from: i64, row_to: i64, old_p: i64, ab: Option<&AbHeaders>) {
        self.ensure_space();
        let detail_row = self.cur;
        let mut wrote = false;
        for x in ranges.iter().filter(|x| x.found) {
            let area = (row_from, x.col_from, row_to, x.col_to);
            let pos = format!("{}!{}", sh.name, range_address(area));
            if x.name == "作業手順" {
                if let Some(ab) = ab {
                    self.place_work_steps_ab(sh, row_from, row_to, ab, kyusho_start_or(ranges, x.col_to), old_p, detail_row);
                    wrote = true;
                    continue;
                }
            }
            let text = join_cells(sh, area, false);
            if !text.is_empty() {
                let col = rules::DETAIL_BLOCKS.iter().find(|b| b.0 == x.name).map(|b| b.2).unwrap_or("");
                let font = source_font(sh, row_from.min(row_to), x.col_from.min(x.col_to));
                self.write(format!("{col}{detail_row}"), CellValue::Text(text), Some(font));
                wrote = true;
                self.log(old_p, x.name, "転記成功", &pos, detail_row);
            } else if x.name != "作業手順" {
                self.log(old_p, x.name, "データ空欄のためスキップ", &pos, 0);
            }
        }
        if wrote {
            self.write(format!("{}{detail_row}", rules::NO_COL_NEW), cell_value(sh, row_from), None);
            self.cur = detail_row + self.opt.pitch;
            self.plan.details_written += 1;
        }
    }

    fn place_work_steps_ab(&mut self, sh: &Sheet, row_from: i64, row_to: i64, ab: &AbHeaders, col_to: i64, old_p: i64, row: i64) {
        let val_a = join_cells(sh, (row_from, ab.col_a, row_to, ab.col_b - 1), false);
        let val_b = join_cells(sh, (row_from, ab.col_b, row_to, col_to), true);
        if val_a.is_empty() && val_b.is_empty() {
            return;
        }
        let (a_from, a_to) = rules::AB_COL_A;
        let b_col = rules::AB_COL_B;
        self.plan.ops.push(Op::Unmerge(format!("{a_from}{row}:{b_col}{row}")));
        if !val_a.is_empty() {
            self.plan.ops.push(Op::Merge(format!("{a_from}{row}:{a_to}{row}")));
            self.write(format!("{a_from}{row}"), CellValue::Text(val_a), Some(source_font(sh, row_from, ab.col_a)));
        }
        if !val_b.is_empty() {
            self.write(format!("{b_col}{row}"), CellValue::Text(val_b), Some(source_font(sh, row_from, ab.col_b)));
        }
        self.debug(format!("    [AB分担転記] {row}行 [{}] / [{}]", ab.name_a, ab.name_b));
        self.log(old_p, "作業手順(AB分担)", "転記成功", &format!("{}!{row_from}行", sh.name), row);
    }

    // ---------------- 写真・図
    fn copy_shapes(&mut self, sh: &Sheet, old_p: i64) {
        while self.page < old_p {
            self.add_page(true);
        }
        for shp in sh.shapes.iter().filter(|s| s.kind != rules::MSO_COMMENT) {
            let photo = matches!(shp.kind, rules::MSO_PICTURE | rules::MSO_LINKED_PICTURE);
            if !(if photo { self.opt.do_photo } else { self.opt.do_shape }) {
                continue;
            }
            let r = self.shape_ref;
            self.shape_ref += 1;
            let tname = shape_type_name(shp.kind);
            self.plan.ops.push(Op::Shape { r#ref: r, sheet: sh.name.clone(), index: shp.index, page_row: page_start_row(old_p), top: shp.top, left: shp.left });
            self.log_event(
                LogEvent {
                    page: old_p,
                    name: if photo { "写真" } else { "図" }.into(),
                    result: format!("位置サイズ保持で複製({tname})"),
                    position: format!("{}!{}", sh.name, shp.name),
                    placed_row: 0,
                    shape_ref: Some(r),
                },
                format!("コピー失敗のためスキップ({tname})"),
                format!("貼付失敗のためスキップ({tname})"),
            );
        }
    }

    // ---------------- 仕上げ(承認済みの直し)
    fn finish(&mut self) {
        let total = self.page;
        self.plan.new_pages = total;
        if self.opt.fix_print_area {
            self.plan.ops.push(Op::PrintArea(format!("$B$1:$Q${}", page_last_row(total))));
        }
        if self.opt.fix_page_numbers {
            for p in 1..=total {
                let cell = if p == 1 { "M2".to_string() } else { format!("M{}", page_start_row(p)) };
                // 原紙 M30 の書き方に合わせる
                self.write(cell, CellValue::Text(format!("全            {total}ページ中{p}")), None);
            }
        }
    }
}

/// GetKyushoStartColOrDefault
fn kyusho_start_or(ranges: &[BlockRange], fallback: i64) -> i64 {
    ranges.iter().find(|x| x.name == "急所" && x.found).map(|x| (x.col_from - 1).min(fallback)).unwrap_or(fallback)
}

/// Cells(r, 1).Value をそのまま渡す(数値は数値、空は Empty)
fn cell_value(sh: &Sheet, r: i64) -> CellValue {
    let cell = sh.cell(r, 1);
    match cell.kind {
        'n' => {
            let v = to_number(&cell.text);
            if v == v.trunc() { CellValue::Int(v as i128) } else { CellValue::Float(v) }
        }
        'e' => CellValue::Empty,
        _ => CellValue::Text(cell.text),
    }
}

/// Main_Transfer の判定部分。旧書式ブックと原紙から配置計画を作る。
/// Err は転記を始められない理由(VBA が MsgBox を出して中断する場面)
pub fn plan_transfer(book: &Book, template: &Sheet, options: Options, today: NaiveDate) -> Result<Plan, String> {
    if !(1..=7).contains(&options.pitch) {
        return Err("行間隔は 1〜7(空けなし〜6行空け)で指定してください。".into());
    }
    if !(options.do_text || options.do_photo || options.do_shape) {
        return Err("転記対象を1つ以上選択してください。".into());
    }
    let pages = select_page_sheets(book);
    if pages.is_empty() {
        return Err("旧書式ブック内に対象シートが見つかりません。".into());
    }
    let problems = validate_template(template);
    if !problems.is_empty() {
        return Err(format!(
            "原紙シート[{}]のレイアウトが想定と異なります。原紙が破損しているか、別のシートに差し替わっている可能性があります。\n{}",
            rules::SHEET_TPL,
            problems.join("\n")
        ));
    }
    let mut pl = Placer::new(options, today);
    pl.plan.pages = pages.iter().map(|(p, how)| PageInfo { sheet: p.sheet.name.clone(), page_no: p.page_no, how: how.clone() }).collect();
    pl.plan.ops.push(Op::Start { delete_from_row: rules::TPL_P1_ROWS + 1, clear: (pl.cur, pl.end) });
    for (i, (p, _)) in pages.iter().enumerate() {
        let old_p = i as i64 + 1;
        pl.debug(format!("--- 旧書式 {old_p}枚目[{}] スキャン開始 ---", p.sheet.name));
        pl.scan_and_place(p.sheet, old_p);
    }
    pl.finish();
    Ok(pl.plan)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn page_rows() {
        assert_eq!([1, 2, 3, 4].map(page_start_row), [1, 30, 53, 76]);
        assert_eq!([1, 2, 3].map(page_last_row), [29, 52, 75]);
    }

    /// 1行空けで 9件目が27行、10件目が次ページの33行。行間隔7で 3件目25行・4件目33行
    #[test]
    fn cursor_sequence() {
        let one: Vec<i64> = (11..28).chain([33]).collect();
        for (pitch, expect) in [(2, vec![11, 13, 15, 17, 19, 21, 23, 25, 27, 33]), (1, one), (7, vec![11, 18, 25, 33])] {
            let mut pl = Placer::new(Options { pitch, ..Options::vba() }, NaiveDate::from_ymd_opt(2026, 10, 2).unwrap());
            let rows: Vec<i64> = expect
                .iter()
                .map(|_| {
                    pl.ensure_space();
                    let r = pl.cur;
                    pl.cur += pitch;
                    r
                })
                .collect();
            assert_eq!(rows, expect);
        }
    }
}

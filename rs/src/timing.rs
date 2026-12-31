//! 1回の転記でどこに何秒かかったか(時間の測定)。
//!
//! 段は2種類:
//! - Excel ブリッジの段: bridge.vbs が「step <TAB> 段 <TAB> Timer」を出すたびに区切る。秒は VBScript の
//!   Timer(真夜中からの秒)の差で測る(受け取った時刻ではないので、出力が遅れて届いても狂わない)
//! - こちらの段: 原紙の確認・配置計画など。`measure()` で囲む
//!
//! 結果は画面(結果欄の「かかった時間」)と、ログの置き場所の `formatconverter_転記時間_<PC名>.csv`
//! (1回1行、Excel で開ける)に残す。失敗・中断したときも、そこまでの時間を残す。

use crate::logging;
use crate::pyval::round_to;
use serde_json::{json, Value};
use std::collections::HashMap;
use std::io::Write;
use std::path::{Path, PathBuf};
use std::time::Instant;

/// CSV の列(1回1行)。段はこのどれかに足し込む
pub const COLUMNS: [(&str, &str); 12] = [
    ("excel_start_read", "Excel起動(読み)"),
    ("open_book", "旧書式を開く"),
    ("read_sheets", "シートの読み取り"),
    ("excel_stop_read", "Excel終了(読み)"),
    ("template", "原紙の確認"),
    ("plan", "配置計画"),
    ("excel_start_apply", "Excel起動(書き)"),
    ("prepare", "原紙を開いて写す"),
    ("write", "書き込み"),
    ("save", "保存"),
    ("excel_stop_apply", "Excel終了(書き)"),
    ("other", "cscriptの起動ほか"),
];

#[derive(Clone, Debug, PartialEq)]
pub struct Row {
    /// COLUMNS のキー
    pub column: String,
    /// 画面に出す段の名前
    pub label: String,
    pub sec: f64,
}

fn row(column: &str, label: impl Into<String>, sec: f64) -> Row {
    Row { column: column.into(), label: label.into(), sec }
}

/// 時刻(エポック秒)
fn now() -> f64 {
    crate::launch_guard::now()
}

#[derive(Clone, Debug)]
pub struct Timings {
    pub started: f64,
    pub finished: f64,
    pub rows: Vec<Row>,
    /// 読み取りの規模(CSV に出す)
    pub sheets_read: i64,
    pub sheets_skipped: i64,
    pub cells_read: i64,
}

impl Default for Timings {
    fn default() -> Self {
        Timings { started: now(), finished: 0.0, rows: vec![], sheets_read: 0, sheets_skipped: 0, cells_read: 0 }
    }
}

impl Timings {
    /// 段を1つ測る
    pub fn measure<T>(&mut self, column: &str, f: impl FnOnce() -> T) -> T {
        let t0 = Instant::now();
        let out = f();
        let label = COLUMNS.iter().find(|c| c.0 == column).map(|c| c.1).unwrap_or(column);
        self.rows.push(row(column, label, t0.elapsed().as_secs_f64()));
        out
    }

    pub fn stop(&mut self) {
        if self.finished == 0.0 {
            self.finished = now();
        }
    }

    pub fn total_sec(&self) -> f64 {
        ((if self.finished != 0.0 { self.finished } else { now() }) - self.started).max(0.0)
    }

    pub fn column_sec(&self, column: &str) -> f64 {
        self.rows.iter().filter(|r| r.column == column).fold(0.0, |s, r| s + r.sec)
    }

    /// 画面に出す内訳(段の順)。同じ名前の段が続けば1行にまとめる(書き込みの途中経過など)
    pub fn to_list(&self) -> Vec<Value> {
        let mut out: Vec<Row> = vec![];
        for r in &self.rows {
            match out.last_mut().filter(|l| l.label == r.label) {
                Some(last) => last.sec = round_to(last.sec + r.sec, 2),
                None => out.push(Row { sec: round_to(r.sec, 2), ..r.clone() }),
            }
        }
        out.into_iter().map(|r| json!({"label": r.label, "sec": r.sec, "column": r.column})).collect()
    }
}

/// bridge.vbs の段([(段, 秒)])を、画面の名前と CSV の列に直す。phase は "read" か "apply"。
///
/// 段の秒の合計と cscript 全体の時間の差は「cscript の起動ほか」に入れる。
pub fn bridge_rows(steps: &[(String, f64)], wall_sec: f64, phase: &str, names: &HashMap<i64, String>) -> Vec<Row> {
    let mut rows: Vec<Row> = vec![];
    let mut opens = 0;
    for (step, sec) in steps {
        let sec = *sec;
        rows.push(match step.split(' ').next().unwrap_or("") {
            "done" if step == "done" => continue,
            "start" if step == "start excel" => row(&format!("excel_start_{phase}"), "Excel の起動", sec),
            "start" if step.starts_with("start ") => row("other", "準備", sec),
            _ if step == "stop excel" => row(&format!("excel_stop_{phase}"), "Excel の終了", sec),
            "open" => {
                opens += 1;
                if phase == "read" {
                    row("open_book", "旧書式ブックを開く", sec)
                } else {
                    row("prepare", if opens == 1 { "原紙を開く" } else { "旧書式ブックを開く(写真・図)" }, sec)
                }
            }
            "create" => row("read_sheets", "読み取りの準備", sec),
            _ if step.starts_with("read sheet ") || step.starts_with("skip sheet ") => {
                let idx: i64 = step.split(' ').nth(2).and_then(|t| t.split('/').next()).and_then(|t| t.parse().ok()).unwrap_or(0);
                let name = names.get(&idx).cloned().unwrap_or_else(|| format!("{idx}枚目"));
                let tail = if step.starts_with("skip") { "(使わないので中身は読まない)" } else { "を読む" };
                row("read_sheets", format!("シート「{name}」{tail}"), sec)
            }
            _ if step == "read plan" => row("prepare", "計画を読む", sec),
            _ if step == "copy template" => row("prepare", "原紙を写す", sec),
            _ if step == "run plan" || step.starts_with("plan ") => row("write", "新書式へ書き込む", sec),
            "save" => row("save", "保存", sec),
            _ => row("other", step.as_str(), sec),
        });
    }
    let gap = wall_sec - rows.iter().fold(0.0, |s, r| s + r.sec);
    if gap > 0.0 {
        rows.push(row("other", "cscript の起動・終了ほか", gap));
    }
    rows
}

/// CSV に残す1回分の結果
#[derive(Default)]
pub struct Outcome<'a> {
    pub outcome: &'a str,
    pub source: &'a str,
    pub old_pages: usize,
    pub new_pages: i64,
    pub shapes: usize,
    pub version: &'a str,
}

fn csv_line(fields: &[String]) -> String {
    let quote = |f: &String| if f.contains([',', '"', '\r', '\n']) { format!("\"{}\"", f.replace('"', "\"\"")) } else { f.clone() };
    fields.iter().map(quote).collect::<Vec<_>>().join(",") + "\r\n"
}

/// `formatconverter_転記時間_<PC名>.csv` に1行足す(無ければ見出しから作る)。書けなくても転記は止めない
pub fn write_csv(folder: &Path, t: &Timings, o: &Outcome) -> Option<PathBuf> {
    let path = folder.join(format!("{}_転記時間_{}.csv", logging::TOOL_LOG_NAME, logging::pc_name()));
    let head: Vec<String> = ["日時", "結果", "旧書式ブック", "合計秒"]
        .into_iter()
        .chain(COLUMNS.iter().map(|c| c.1))
        .chain(["読んだシート", "飛ばしたシート", "読んだセル", "旧ページ", "新ページ", "写真・図", "版"])
        .map(String::from)
        .collect();
    let at = chrono::DateTime::from_timestamp_micros((t.started * 1e6) as i64)?.with_timezone(&chrono::Local);
    let mut line = vec![at.format("%Y/%m/%d %H:%M:%S").to_string(), o.outcome.into(), o.source.into(), format!("{:.1}", t.total_sec())];
    line.extend(COLUMNS.iter().map(|c| format!("{:.2}", t.column_sec(c.0))));
    line.extend([t.sheets_read, t.sheets_skipped, t.cells_read, o.old_pages as i64, o.new_pages, o.shapes as i64].map(|n| n.to_string()));
    line.push(o.version.into());
    std::fs::create_dir_all(folder).ok()?;
    let new = std::fs::metadata(&path).map(|m| m.len() == 0).unwrap_or(true);
    // 先頭の BOM: Excel で開いたときに文字化けしない
    let text = if new { format!("\u{feff}{}{}", csv_line(&head), csv_line(&line)) } else { csv_line(&line) };
    std::fs::OpenOptions::new().create(true).append(true).open(&path).ok()?.write_all(text.as_bytes()).ok()?;
    Some(path)
}

/// 画面に出す秒(1分を超えたら「1分 5.2秒」)
pub fn seconds_text(sec: f64) -> String {
    if sec >= 60.0 {
        format!("{}分 {:.1}秒", (sec / 60.0).floor(), sec % 60.0)
    } else {
        format!("{sec:.1}秒")
    }
}

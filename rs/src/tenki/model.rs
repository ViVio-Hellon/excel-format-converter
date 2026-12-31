//! 旧書式ブックの格子(VBA が Range 越しに見ていたもの)。
//!
//! - kind: 's' 文字 / 'n' 数値 / 'd' 日付 / 'b' 真偽 / 'e' 値なし(書式だけ)
//! - text: VBA の CStr(Range.Value)。日付は "yyyy/mm/dd"(日本語環境)
//! - bold: セル内で混在なら None(VBA の Font.Bold が Null)
//! - color: "RRGGBB"、混在なら None(Font.Color が Null)。自動は "000000"
//! - 結合範囲の左上以外のセルは kind='e'(VBA から見て Empty)

use serde_json::Value;
use std::collections::HashMap;

/// r1, c1, r2, c2(1 始まり・両端含む)
pub type Area = (i64, i64, i64, i64);

#[derive(Clone, Debug, PartialEq)]
pub struct Cell {
    pub kind: char,
    pub text: String,
    pub bold: Option<bool>,
    pub color: Option<String>,
}

impl Cell {
    /// VBA IsEmpty(Range.Value)
    pub fn is_empty(&self) -> bool {
        self.kind == 'e'
    }
}

pub fn empty_cell() -> Cell {
    Cell { kind: 'e', text: String::new(), bold: Some(false), color: Some("000000".into()) }
}

#[derive(Clone, Debug, PartialEq)]
pub struct Shape {
    pub index: i64,
    pub name: String,
    pub kind: i64,
    pub top: f64,
    pub left: f64,
}

#[derive(Clone, Debug)]
pub struct Sheet {
    pub name: String,
    pub visible: bool,
    /// 中身まで読んだか(隠しシート・使わないシートは読まない)
    pub read: bool,
    pub used: Area,
    pub cells: HashMap<(i64, i64), Cell>,
    pub merges: Vec<Area>,
    pub shapes: Vec<Shape>,
    merge_of: HashMap<(i64, i64), Area>,
}

impl Sheet {
    pub fn new(name: &str, visible: bool, used: Area) -> Sheet {
        Sheet { name: name.into(), visible, read: true, used, cells: HashMap::new(), merges: vec![], shapes: vec![], merge_of: HashMap::new() }
    }

    pub fn add_merge(&mut self, a: Area) {
        self.merges.push(a);
        for r in a.0..=a.2 {
            for c in a.1..=a.3 {
                self.merge_of.insert((r, c), a);
            }
        }
    }

    pub fn cell(&self, r: i64, c: i64) -> Cell {
        self.cells.get(&(r, c)).cloned().unwrap_or_else(empty_cell)
    }

    pub fn is_empty(&self, r: i64, c: i64) -> bool {
        self.cells.get(&(r, c)).map(Cell::is_empty).unwrap_or(true)
    }

    /// CStr(Cells(r, c).Value)
    pub fn text(&self, r: i64, c: i64) -> &str {
        self.cells.get(&(r, c)).map(|x| x.text.as_str()).unwrap_or("")
    }

    pub fn is_merged(&self, r: i64, c: i64) -> bool {
        self.merge_of.contains_key(&(r, c))
    }

    pub fn merge_area(&self, r: i64, c: i64) -> Area {
        self.merge_of.get(&(r, c)).copied().unwrap_or((r, c, r, c))
    }

    pub fn top_left(&self, r: i64, c: i64) -> (i64, i64) {
        let a = self.merge_area(r, c);
        (a.0, a.1)
    }

    /// Cells(Rows.Count, c).End(xlUp).Row。列が空なら 1
    pub fn column_last_row(&self, c: i64) -> i64 {
        self.cells.iter().filter(|((_, cc), x)| *cc == c && !x.is_empty()).map(|((r, _), _)| *r).max().unwrap_or(1)
    }

    /// 試験の格子(JSON)から
    pub fn from_json(d: &Value) -> Sheet {
        let int = |v: &Value| v.as_i64().unwrap_or(0);
        let area = |v: &Value| (int(&v[0]), int(&v[1]), int(&v[2]), int(&v[3]));
        let used = if d["used"].is_array() { area(&d["used"]) } else { (1, 1, 1, 1) };
        let mut sh = Sheet::new(d["name"].as_str().unwrap_or(""), d["visible"].as_bool().unwrap_or(true), used);
        for row in d["cells"].as_array().into_iter().flatten() {
            sh.cells.insert(
                (int(&row[0]), int(&row[1])),
                Cell {
                    kind: row[2].as_str().and_then(|s| s.chars().next()).unwrap_or('e'),
                    text: row[3].as_str().unwrap_or("").into(),
                    bold: row[4].as_bool(),
                    color: row[5].as_str().map(String::from),
                },
            );
        }
        for m in d["merges"].as_array().into_iter().flatten() {
            sh.add_merge(area(m));
        }
        for (i, s) in d["shapes"].as_array().into_iter().flatten().enumerate() {
            sh.shapes.push(Shape {
                index: s["index"].as_i64().unwrap_or(i as i64 + 1),
                name: s["name"].as_str().unwrap_or("").into(),
                kind: int(&s["type"]),
                top: s["top"].as_f64().unwrap_or(0.0),
                left: s["left"].as_f64().unwrap_or(0.0),
            });
        }
        sh
    }
}

#[derive(Clone, Debug)]
pub struct Book {
    pub source: String,
    pub sheets: Vec<Sheet>,
}

impl Book {
    pub fn from_json(d: &Value) -> Book {
        Book { source: d["source"].as_str().unwrap_or("").into(), sheets: d["sheets"].as_array().into_iter().flatten().map(Sheet::from_json).collect() }
    }
}

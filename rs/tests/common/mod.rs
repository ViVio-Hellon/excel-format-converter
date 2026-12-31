//! 試験の共通の部品: 見本の読み方と、配置計画を原紙の模型に当てる「再現」。
#![allow(dead_code)]

use format_converter::tenki::model::{Book, Sheet};
use format_converter::tenki::placer::{plan_transfer, CellValue, Font, Op, Plan};
use format_converter::tenki::rules::Options;
use regex::Regex;
use serde_json::{json, Value};
use std::collections::{BTreeMap, HashMap};
use std::path::{Path, PathBuf};

/// VBA の実出力がある旧書式 4 冊
pub const CODES: [&str; 4] = ["7-1-2", "7-3-1-1", "11-3-1", "14-5"];

pub fn repo() -> PathBuf {
    Path::new(env!("CARGO_MANIFEST_DIR")).parent().unwrap().to_path_buf()
}

/// tests/golden の見本(1 と 1.0 は同じ。Excel では数値はすべて Double)
pub fn load(name: &str) -> Value {
    let p = repo().join("tests/golden").join(name);
    serde_json::from_str(&std::fs::read_to_string(&p).unwrap_or_else(|e| panic!("{}: {e}", p.display()))).unwrap()
}

pub fn grid(code: &str) -> Book {
    Book::from_json(&load(&format!("grids/{code}.json")))
}

pub fn template_sheet() -> Sheet {
    let t = load("template.json");
    let cells: Vec<Value> = t["cells"]
        .as_array()
        .unwrap()
        .iter()
        .map(|c| {
            let (kind, text) = match &c["v"] {
                Value::Null => ("e", String::new()),
                Value::String(s) => ("s", s.clone()),
                n => ("n", n.to_string()),
            };
            json!([c["r"], c["c"], kind, text, c["font"]["bold"], c["font"]["color"]])
        })
        .collect();
    Sheet::from_json(&json!({"name": t["name"], "visible": true, "used": [1, 1, t["max_row"], 17], "merges": t["merges"], "cells": cells}))
}

pub fn plan(code: &str, options: Options) -> Plan {
    plan_transfer(&grid(code), &template_sheet(), options, chrono::Local::now().date_naive()).unwrap()
}

pub fn log_rows(plan: &Plan) -> Value {
    json!(plan.log.rows(&HashMap::new()))
}

/// 計画の値 → 比べる形
pub fn value_json(v: &CellValue) -> Value {
    match v {
        CellValue::Text(t) => json!(t),
        CellValue::Int(n) => json!(*n as f64),
        CellValue::Float(f) => json!(f),
        CellValue::Empty => json!(""),
    }
}

type At = (i64, i64);
type Area = [i64; 4];

pub fn parse_addr(a: &str) -> At {
    let split = a.find(|c: char| c.is_ascii_digit()).unwrap();
    (a[split..].parse().unwrap(), a[..split].bytes().fold(0, |n, b| n * 26 + (b - b'A') as i64 + 1))
}

pub fn addr((r, c): At) -> String {
    format!("{}{r}", format_converter::tenki::placer::col_letter(c))
}

/// 数値を f64 に揃える
pub fn num(v: &Value) -> Value {
    v.as_f64().map(|f| json!(f)).unwrap_or_else(|| v.clone())
}

/// 転記結果シートの、比べる所だけ
#[derive(Clone, Debug, Default, PartialEq)]
pub struct Looks {
    pub values: BTreeMap<String, Value>,
    /// 書体が Meiryo UI のセル(転記で書いたセル) → [太字, 色]
    pub fonts: BTreeMap<String, Value>,
    pub merges: Vec<Area>,
    pub print_area: String,
    pub breaks: Vec<i64>,
}

fn area(v: &Value) -> Area {
    [0, 1, 2, 3].map(|i| v[i].as_i64().unwrap())
}

/// VBA の実出力(tests/golden/expected)
pub fn expected(code: &str) -> (Looks, Value) {
    let e = load(&format!("expected/{code}.json"));
    let map = |k: &str, f: &dyn Fn(&Value) -> Value| e[k].as_object().unwrap().iter().map(|(a, v)| (a.clone(), f(v))).collect();
    let mut looks = Looks {
        values: map("values", &num),
        fonts: map("fonts", &|f| json!([f["bold"], f["color"]])),
        merges: e["merges"].as_array().unwrap().iter().map(area).collect(),
        print_area: e["print_area"].as_str().unwrap().split('!').nth(1).unwrap().into(),
        breaks: e["row_breaks"].as_array().unwrap().iter().map(|v| v.as_i64().unwrap()).collect(),
    };
    looks.merges.sort();
    looks.breaks.sort();
    (looks, e)
}

/// 配置計画を原紙の模型に当てて、Excel ブリッジが作るはずのシートを再現する。
///
/// Excel の挙動のうち出力を左右するものだけを持つ:
/// - 30行目以降の削除で印刷範囲が B1:Q29 に縮む / 改ページ 52 が消える
/// - ページ追加は原紙 30〜52 行(値・書体・表示形式・結合)の複製と、先頭行の前の改ページ
/// - Range.Value に文字列を入れると、数字だけなら数値になる(表示形式 @ のセルを除く)
/// - 結合セルへの書き込みは左上へ。Font の太字・色が null なら変えない
pub struct Replay {
    tpl: Value,
    values: HashMap<At, Value>,
    /// 書体(名前, 太字, 色)
    fonts: HashMap<At, (Value, Value, Value)>,
    formats: HashMap<At, String>,
    merges: Vec<Area>,
    breaks: Vec<i64>,
    print_area: String,
    pub max_row: i64,
}

impl Replay {
    pub fn of(plan: &Plan) -> Replay {
        let tpl = load("template.json");
        let mut s = Replay {
            values: HashMap::new(),
            fonts: HashMap::new(),
            formats: HashMap::new(),
            merges: tpl["merges"].as_array().unwrap().iter().map(area).collect(),
            breaks: tpl["row_breaks"].as_array().unwrap().iter().map(|v| v.as_i64().unwrap()).collect(),
            print_area: tpl["print_area"].as_str().unwrap().split('!').nth(1).unwrap().into(),
            max_row: tpl["max_row"].as_i64().unwrap(),
            tpl,
        };
        s.copy_cells(1, i64::MAX, 0);
        for op in &plan.ops {
            s.apply(op);
        }
        s
    }

    fn copy_cells(&mut self, from: i64, to: i64, shift: i64) {
        for c in self.tpl["cells"].as_array().unwrap() {
            let (r, col) = (c["r"].as_i64().unwrap(), c["c"].as_i64().unwrap());
            if (from..=to).contains(&r) {
                let k = (r + shift, col);
                if !c["v"].is_null() {
                    self.values.insert(k, num(&c["v"]));
                }
                let f = &c["font"];
                self.fonts.insert(k, (f["name"].clone(), f["bold"].clone(), f["color"].clone()));
                self.formats.insert(k, c["fmt"].as_str().unwrap().into());
            }
        }
    }

    fn clear(&mut self, rows: (i64, i64)) {
        self.values.retain(|k, _| !(rows.0..=rows.1).contains(&k.0));
    }

    fn merge_of(&self, (r, c): At) -> Option<Area> {
        self.merges.iter().copied().find(|m| (m[0]..=m[2]).contains(&r) && (m[1]..=m[3]).contains(&c))
    }

    fn range(rg: &str) -> Area {
        let (a, b) = rg.split_once(':').unwrap();
        let ((r1, c1), (r2, c2)) = (parse_addr(a), parse_addr(b));
        [r1, c1, r2, c2]
    }

    fn write(&mut self, a: &str, value: &CellValue, font: Option<&Font>) {
        let k = parse_addr(a);
        let k = self.merge_of(k).map(|m| (m[0], m[1])).unwrap_or(k);
        let value = match value {
            CellValue::Text(t) if self.formats.get(&k).map(String::as_str) != Some("@") && Regex::new(r"^[+-]?\d+$").unwrap().is_match(t.trim()) => {
                json!(t.trim().parse::<f64>().unwrap())
            }
            other => value_json(other),
        };
        if value == json!("") {
            self.values.remove(&k);
        } else {
            self.values.insert(k, value);
        }
        if let Some(f) = font {
            let slot = self.fonts.entry(k).or_insert((Value::Null, json!(false), Value::Null));
            slot.0 = json!("Meiryo UI");
            if let Some(b) = f.bold {
                slot.1 = json!(b);
            }
            if let Some(c) = &f.color {
                slot.2 = json!(c);
            }
        }
    }

    fn apply(&mut self, op: &Op) {
        match op {
            Op::Start { delete_from_row: r0, clear } => {
                self.values.retain(|k, _| k.0 < *r0);
                self.fonts.retain(|k, _| k.0 < *r0);
                self.formats.retain(|k, _| k.0 < *r0);
                self.merges.retain(|m| m[2] < *r0);
                self.breaks.retain(|b| *b < *r0);
                let last: i64 = self.print_area.rsplit('$').next().unwrap().parse().unwrap();
                if last >= *r0 {
                    self.print_area = format!("$B$1:$Q${}", r0 - 1);
                }
                self.max_row = r0 - 1;
                self.clear(*clear);
            }
            Op::AddPage { top, clear, .. } => {
                self.copy_cells(30, 52, top - 30);
                let added: Vec<Area> = self.tpl["merges"].as_array().unwrap().iter().map(area).filter(|m| (30..=52).contains(&m[0])).collect();
                self.merges.extend(added.iter().map(|m| [m[0] - 30 + top, m[1], m[2] - 30 + top, m[3]]));
                if !self.breaks.contains(&(top - 1)) {
                    self.breaks.push(top - 1);
                }
                self.max_row = self.max_row.max(top + 22);
                self.clear(*clear);
            }
            Op::Write { cell, value, font } => self.write(cell, value, font.as_ref()),
            Op::Unmerge(rg) => {
                let rg = Self::range(rg);
                self.merges.retain(|m| *m != rg);
            }
            Op::Merge(rg) => {
                let rg = Self::range(rg);
                if (rg[1]..=rg[3]).all(|c| self.merge_of((rg[0], c)).is_none()) {
                    self.merges.push(rg);
                }
            }
            Op::PrintArea(rg) => self.print_area = rg.clone(),
            Op::Shape { .. } | Op::Log { .. } => {}
        }
    }

    pub fn looks(&self) -> Looks {
        let mut looks = Looks {
            values: self.values.iter().map(|(k, v)| (addr(*k), v.clone())).collect(),
            fonts: self.fonts.iter().filter(|f| f.1 .0 == "Meiryo UI").map(|(k, f)| (addr(*k), json!([f.1, f.2]))).collect(),
            merges: self.merges.clone(),
            print_area: self.print_area.clone(),
            breaks: self.breaks.clone(),
        };
        looks.merges.sort();
        looks.breaks.sort();
        looks
    }
}

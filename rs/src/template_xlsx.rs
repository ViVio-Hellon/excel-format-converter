//! 原紙 .xlsx のセル値を読む(主要ラベルの確認用)。Excel は使わない。
//!
//! ふりがな(`<rPh>`)は本文ではないので除く(日本語の原紙では「分類ＮＯブンルイ」のように混ざる)。

use crate::bridge::BridgeError;
use crate::tenki::model::{Cell, Sheet};
use regex::Regex;
use roxmltree::{Document, Node};
use std::collections::HashMap;
use std::io::Read;
use std::path::Path;

const REL_NS: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

type Zip = zip::ZipArchive<std::fs::File>;

fn text_of(node: Node) -> String {
    node.children().find(|c| c.has_tag_name_local("t")).and_then(|t| t.text()).unwrap_or("").to_string()
}

trait Local {
    fn has_tag_name_local(&self, name: &str) -> bool;
}
impl Local for Node<'_, '_> {
    fn has_tag_name_local(&self, name: &str) -> bool {
        self.is_element() && self.tag_name().name() == name
    }
}

fn part(zip: &mut Zip, name: &str) -> Option<String> {
    let mut s = String::new();
    zip.by_name(name).ok()?.read_to_string(&mut s).ok()?;
    Some(s)
}

/// 日付の書式が付いたスタイルの番号
fn date_styles(xml: &str) -> Vec<bool> {
    let Ok(doc) = Document::parse(xml) else { return vec![] };
    let quoted = Regex::new("\"[^\"]*\"").unwrap();
    let letters = Regex::new("(?i)[ymdhs]").unwrap();
    let custom: Vec<i64> = doc
        .descendants()
        .filter(|n| n.has_tag_name_local("numFmt") && letters.is_match(&quoted.replace_all(n.attribute("formatCode").unwrap_or(""), "")))
        .filter_map(|n| n.attribute("numFmtId")?.parse().ok())
        .collect();
    let Some(xfs) = doc.descendants().find(|n| n.has_tag_name_local("cellXfs")) else { return vec![] };
    xfs.children()
        .filter(|n| n.has_tag_name_local("xf"))
        .map(|n| {
            let id: i64 = n.attribute("numFmtId").and_then(|v| v.parse().ok()).unwrap_or(0);
            (14..23).contains(&id) || (45..48).contains(&id) || custom.contains(&id)
        })
        .collect()
}

/// (種類, 文字)。値が無ければ None
fn cell_value(c: Node, strings: &[String], dates: &[bool]) -> Option<(char, String)> {
    let ctype = c.attribute("t").unwrap_or("");
    if ctype == "inlineStr" {
        let is = c.children().find(|n| n.has_tag_name_local("is"))?;
        return Some(('s', is.descendants().filter(|n| n.has_tag_name_local("t")).filter_map(|n| n.text()).collect()));
    }
    let raw = c.children().find(|n| n.has_tag_name_local("v"))?.text()?;
    Some(match ctype {
        "s" => ('s', raw.parse::<usize>().ok().and_then(|i| strings.get(i)).cloned().unwrap_or_else(|| raw.into())),
        "str" | "e" => ('s', raw.into()),
        "b" => ('n', if matches!(raw, "0" | "false" | "FALSE") { "False" } else { "True" }.into()),
        _ => match crate::pyval::parse_float(raw) {
            None => ('s', raw.into()),
            Some(v) => {
                let style: usize = c.attribute("s").and_then(|s| s.parse().ok()).unwrap_or(0);
                if dates.get(style).copied().unwrap_or(false) {
                    let at = chrono::NaiveDate::from_ymd_opt(1899, 12, 30).unwrap().and_hms_opt(0, 0, 0).unwrap() + chrono::Duration::milliseconds((v * 86_400_000.0).round() as i64);
                    ('n', at.format("%Y-%m-%d %H:%M:%S").to_string())
                } else if v.fract() == 0.0 && v.abs() < 9007199254740992.0 {
                    ('n', format!("{v:.0}"))
                } else {
                    ('n', crate::pyval::py_float(v))
                }
            }
        },
    })
}

/// "B7" → (7, 2)
fn cell_ref(r: &str) -> Option<(i64, i64)> {
    let col = r.bytes().take_while(u8::is_ascii_uppercase).fold(0i64, |n, b| n * 26 + (b - b'A') as i64 + 1);
    let row: i64 = r.trim_start_matches(|c: char| c.is_ascii_uppercase()).parse().ok()?;
    (col > 0).then_some((row, col))
}

/// 原紙 .xlsx から指定シートのセル値を読む。
pub fn read_template(path: &Path, sheet_name: &str) -> Result<Sheet, BridgeError> {
    if !path.is_file() {
        return Err(BridgeError::new(format!("原紙が見つかりません。\n{}", path.display())));
    }
    let bad = || BridgeError::new(format!("原紙を .xlsx として読めません。\n{}", path.display()));
    let mut zip = std::fs::File::open(path).ok().and_then(|f| zip::ZipArchive::new(f).ok()).ok_or_else(bad)?;

    let strings: Vec<String> = match part(&mut zip, "xl/sharedStrings.xml") {
        None => vec![],
        Some(xml) => Document::parse(&xml)
            .map_err(|_| bad())?
            .root_element()
            .children()
            .filter(|n| n.has_tag_name_local("si"))
            .map(|si| text_of(si) + &si.children().filter(|n| n.has_tag_name_local("r")).map(text_of).collect::<String>())
            .collect(),
    };
    let dates = part(&mut zip, "xl/styles.xml").map(|x| date_styles(&x)).unwrap_or_default();

    let rels_xml = part(&mut zip, "xl/_rels/workbook.xml.rels").ok_or_else(bad)?;
    let rels = Document::parse(&rels_xml).map_err(|_| bad())?;
    let targets: HashMap<&str, String> = rels
        .root_element()
        .children()
        .filter_map(|n| {
            let t = n.attribute("Target")?;
            let full = if t.starts_with('/') { t.trim_start_matches('/').to_string() } else if t.starts_with("xl/") { t.to_string() } else { format!("xl/{t}") };
            Some((n.attribute("Id")?, full.replace("xl/worksheets/../", "xl/")))
        })
        .collect();
    let book_xml = part(&mut zip, "xl/workbook.xml").ok_or_else(bad)?;
    let book = Document::parse(&book_xml).map_err(|_| bad())?;
    let sheets: Vec<(&str, &String)> = book
        .descendants()
        .filter(|n| n.has_tag_name_local("sheet"))
        .filter_map(|n| Some((n.attribute("name").unwrap_or("Sheet"), targets.get(n.attribute((REL_NS, "id"))?)?)))
        .filter(|(_, p)| zip.index_for_name(p).is_some())
        .collect();
    let Some((_, sheet_part)) = sheets.iter().find(|(n, _)| *n == sheet_name) else {
        let names: Vec<&str> = sheets.iter().map(|s| s.0).collect();
        return Err(BridgeError::new(format!("原紙にシート「{sheet_name}」がありません。あるシート: {}", names.join(", "))));
    };
    let xml = part(&mut zip, sheet_part).ok_or_else(bad)?;
    let doc = Document::parse(&xml).map_err(|_| bad())?;

    let mut sh = Sheet::new(sheet_name, true, (1, 1, 1, 17));
    for c in doc.descendants().filter(|n| n.has_tag_name_local("c")) {
        let (Some(pos), Some((kind, text))) = (cell_ref(c.attribute("r").unwrap_or("")), cell_value(c, &strings, &dates)) else { continue };
        sh.used.2 = sh.used.2.max(pos.0);
        sh.cells.insert(pos, Cell { kind, text, bold: Some(false), color: Some("000000".into()) });
    }
    Ok(sh)
}

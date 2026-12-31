//! bridge.vbs を本当に動かす(Excel の代わりに VBScript で書いた偽の Excel = tests/vbs/fake_excel.vbs)。
//!
//! Windows では本物の cscript、Linux では Wine の cscript。写しの bridge.vbs に偽の Excel を足して、
//! 読み取り(read)と書き込み(apply)を最初から最後まで走らせ、VBA の実出力・格子と突き合わせる。
//! 写しで変えるのは、Wine の VBScript では書けない・動かない所だけ(fake_excel.vbs の頭書き)。
//! 本物の Excel での確認は別に要る(docs/Rust移行台帳.md「実機待ち」)。

mod common;

use common::*;
use format_converter::bridge::{self, esc, unesc};
use format_converter::tenki::model::{Cell, Sheet};
use format_converter::tenki::placer::Op;
use format_converter::tenki::rules::{self, Options};
use regex::Regex;
use serde_json::{json, Value};
use std::collections::{BTreeMap, BTreeSet};
use std::path::{Path, PathBuf};
use std::process::Command;

fn read(p: &str) -> String {
    let raw = std::fs::read(repo().join(p)).unwrap();
    assert!(raw.is_ascii(), "{p} に ASCII でない字がある");
    String::from_utf8(raw).unwrap().replace("\r\n", "\n")
}

/// bridge.vbs の写し + 偽の Excel。変える箇所は数を確かめる(bridge.vbs が変わったら気づく)
fn script_under_test() -> String {
    let mut src = read("excel_bridge/bridge.vbs");
    for (old, new, n) in [
        (r#"Set xl = CreateObject\("Excel\.Application"\)"#, "Set xl = New FakeExcel", 1),
        (r"WScript\.StdErr\.WriteLine msg", r#"WScript.Echo "FAIL" & vbTab & code & vbTab & msg"#, 1),
        (r"\.Type\b", ".ShapeType", 2),
        (r"\.End\(", ".EndAt(", 1),
    ] {
        let re = Regex::new(old).unwrap();
        assert_eq!(re.find_iter(&src).count(), n, "{old}");
        src = re.replace_all(&src, new).into_owned();
    }
    src += "\n";
    src += &read("tests/vbs/fake_excel.vbs");
    if !cfg!(windows) {
        src += "\n";
        src += &read("tests/vbs/wine_shims.vbs");
    }
    src.replace('\n', "\r\n")
}

struct Bench {
    dir: tempfile::TempDir,
}

/// 動かせる cscript が無ければ None(試験を飛ばす)。CI では飛ばさない
fn bench() -> Option<Bench> {
    let have = cfg!(windows) || Command::new("wine").arg("--version").output().is_ok();
    if !have {
        assert!(std::env::var("CI").is_err(), "CI で cscript が動かせません");
        eprintln!("Wine が無いので飛ばします");
        return None;
    }
    let dir = tempfile::tempdir().unwrap();
    std::fs::write(dir.path().join("bridge_under_test.vbs"), script_under_test()).unwrap();
    let b = Bench { dir };
    b.write("template.book", &template_book_lines());
    Some(b)
}

impl Bench {
    fn at(&self, name: &str) -> PathBuf {
        self.dir.path().join(name)
    }

    fn write(&self, name: &str, lines: &[String]) {
        let text = format!("\u{feff}{}\r\n", lines.join("\r\n"));
        std::fs::write(self.at(name), text.encode_utf16().flat_map(u16::to_le_bytes).collect::<Vec<u8>>()).unwrap();
    }

    /// 作業フォルダから相対で渡す(cscript は "/" で始まる引数をオプションと読む)
    fn script(&self, file: &str, args: &[&str]) -> String {
        let mut c = if cfg!(windows) { Command::new("cscript") } else { Command::new("wine") };
        if !cfg!(windows) {
            c.arg("cscript").env("WINEDEBUG", "-all");
            if std::env::var("WINEPREFIX").is_err() {
                c.env("WINEPREFIX", self.at("wine"));
            }
        }
        let out = c.arg("//nologo").arg(file).args(args).current_dir(self.dir.path()).output().unwrap();
        String::from_utf8_lossy(&out.stdout).replace('\r', "")
    }

    fn cscript(&self, args: &[&str]) -> String {
        self.script("bridge_under_test.vbs", args)
    }

    /// 合図のファイルは作業フォルダから相対で書く(本体は実際の場所を書くが、Wine では読めない)
    fn options(&self, name: &str, cancel: Option<&str>) {
        let mut lines = bridge::read_option_lines(None);
        lines.extend(cancel.map(|c| format!("cancel\t{c}")));
        self.write(name, &lines);
    }

    fn apply(&self, code: &str, name: &str, options: Options, shapes: &[(&str, i64, f64, f64)]) -> (format_converter::tenki::placer::Plan, bridge::ApplyResult, Vec<Saved>) {
        let old = format!("{name}.old.book");
        self.write(&old, &grid_book_lines(code, shapes));
        let mut book = grid(code);
        if !shapes.is_empty() {
            let own = |(i, s): (usize, &(&str, i64, f64, f64))| format_converter::tenki::model::Shape { index: i as i64 + 1, name: s.0.into(), kind: s.1, top: s.2, left: s.3 };
            book.sheets.iter_mut().find(|s| s.name == "作業標準").unwrap().shapes = shapes.iter().enumerate().map(own).collect();
        }
        let plan = format_converter::tenki::placer::plan_transfer(&book, &template_sheet(), options, chrono::Local::now().date_naive()).unwrap();
        let (p, out, res) = (format!("{name}.plan.tsv"), format!("{name}.out.xlsx"), format!("{name}.result.tsv"));
        self.write(&p, &bridge::plan_lines(&plan, None));
        finished(&self.cscript(&["apply", &p, "template.book", &old, &out, &res]));
        let result = bridge::parse_apply_result(&self.at(&res)).unwrap();
        assert_eq!(result.saved, Some(PathBuf::from(&out)));
        (plan, result, saved_book(&self.at(&out)))
    }
}

fn finished(out: &str) {
    assert!(!out.lines().any(|l| l.starts_with("FAIL")) && out.contains("step\tdone"), "{out}");
}

// ------------------------------------------------------------------ 偽の Excel が読むブック
fn text(v: &Value) -> String {
    v.as_str().map(String::from).unwrap_or_else(|| v.to_string())
}

fn bold(v: &Value) -> &'static str {
    match v.as_bool() {
        None => "",
        Some(true) => "1",
        Some(false) => "0",
    }
}

/// 空のセルでも bridge.vbs が書き出すもの(R14: 既定でない書体)
fn has_format(c: &Value) -> bool {
    c[4] != json!(false) || c[5] != json!("000000")
}

fn joined(head: &str, v: &Value) -> String {
    format!("{head}\t{}", v.as_array().unwrap().iter().map(|x| x.to_string()).collect::<Vec<_>>().join("\t"))
}

fn grid_book_lines(code: &str, shapes: &[(&str, i64, f64, f64)]) -> Vec<String> {
    let g = load(&format!("grids/{code}.json"));
    let mut out = vec![];
    for sh in g["sheets"].as_array().unwrap() {
        let name = sh["name"].as_str().unwrap();
        out.push(joined(&format!("sheet\t{}\t{}", esc(name), if sh["visible"] == json!(true) { -1 } else { 0 }), &sh["used"]));
        for c in sh["cells"].as_array().unwrap().iter().filter(|c| c[2] != "e" || has_format(c)) {
            out.push(format!("cell\t{}\t{}\t{}\t{}\t{}\t{}\tGeneral\t", c[0], c[1], c[2].as_str().unwrap(), esc(c[3].as_str().unwrap()), bold(&c[4]), c[5].as_str().unwrap_or("")));
        }
        out.extend(sh["merges"].as_array().unwrap().iter().map(|m| joined("merge", m)));
        if name == "作業標準" {
            out.extend(shapes.iter().map(|s| format!("shape\t{}\t{}\t{}\t{}\t-1", esc(s.0), s.1, s.2, s.3)));
        }
    }
    out
}

fn template_book_lines() -> Vec<String> {
    let t = load("template.json");
    // Excel が「数字だけの文字」を数値にするとき、全角の空白・数字も扱う(Wine には ChrW が無いので渡す)
    let mut out = vec!["chars\t\u{3000}\t０１２３４５６７８９".to_string(), format!("sheet\t{}\t-1\t0\t0\t0\t0", esc(t["name"].as_str().unwrap()))];
    for c in t["cells"].as_array().unwrap() {
        let kind = if c["v"].is_null() { "e" } else if c["v"].is_string() { "s" } else { "n" };
        let v = if c["v"].is_null() { String::new() } else { text(&c["v"]) };
        let f = &c["font"];
        out.push(format!("cell\t{}\t{}\t{kind}\t{}\t{}\t{}\t{}\t{}", c["r"], c["c"], esc(&v), bold(&f["bold"]), f["color"].as_str().unwrap_or(""), esc(c["fmt"].as_str().unwrap()), esc(f["name"].as_str().unwrap_or(""))));
    }
    out.extend(t["merges"].as_array().unwrap().iter().map(|m| joined("merge", m)));
    out.push(format!("printarea\t{}", t["print_area"].as_str().unwrap().split('!').nth(1).unwrap()));
    out.extend(t["row_breaks"].as_array().unwrap().iter().map(|b| format!("break\t{b}")));
    out
}

// ------------------------------------------------------------------ 偽の Excel が保存したブック
#[derive(Default)]
struct Saved {
    name: String,
    looks: Looks,
    cells: BTreeMap<(i64, i64), Value>,
    /// (上, 左)
    shapes: Vec<(f64, f64)>,
}

fn saved_book(p: &Path) -> Vec<Saved> {
    let raw = std::fs::read(p).unwrap();
    let units: Vec<u16> = raw.chunks(2).map(|c| u16::from_le_bytes([c[0], c[1]])).collect();
    let text = String::from_utf16(&units).unwrap();
    let mut out: Vec<Saved> = vec![];
    for line in text.trim_start_matches('\u{feff}').lines().filter(|l| !l.is_empty()) {
        let p: Vec<&str> = line.split('\t').collect();
        let n = |i: usize| p[i].parse::<i64>().unwrap();
        if p[0] == "sheet" {
            out.push(Saved { name: unesc(p[1]), ..Default::default() });
            continue;
        }
        let cur = out.last_mut().unwrap();
        match p[0] {
            "v" => {
                let v = if p[3] == "n" { json!(p[4].parse::<f64>().unwrap()) } else { json!(unesc(p[4])) };
                cur.looks.values.insert(addr((n(1), n(2))), v.clone());
                cur.cells.insert((n(1), n(2)), v);
            }
            "f" if unesc(p[3]) == "Meiryo UI" => {
                let b = if p[4].is_empty() { Value::Null } else { json!(p[4] == "1") };
                let c = if p[5].is_empty() { Value::Null } else { json!(p[5]) };
                cur.looks.fonts.insert(addr((n(1), n(2))), json!([b, c]));
            }
            "m" => cur.looks.merges.push([n(1), n(2), n(3), n(4)]),
            "pa" => cur.looks.print_area = p.get(1).unwrap_or(&"").to_string(),
            "br" => cur.looks.breaks.push(n(1)),
            "shape" => cur.shapes.push((p[3].parse().unwrap(), p[4].parse().unwrap())),
            _ => {}
        }
    }
    for s in &mut out {
        s.looks.merges.sort();
        s.looks.breaks.sort();
    }
    out
}

/// 転記ログの2行目から、先頭5列(処理日時は除く)
fn saved_log(s: &Saved) -> Value {
    let last = s.cells.keys().map(|k| k.0).max().unwrap_or(1);
    let cell = |r, c| match s.cells.get(&(r, c)) {
        Some(Value::Number(n)) if n.as_f64().unwrap().fract() == 0.0 => json!(format!("{}", n.as_f64().unwrap())),
        Some(v) => v.clone(),
        None => Value::Null,
    };
    (2..=last).map(|r| (1..=5).map(|c| cell(r, c)).collect::<Value>()).collect()
}

// ------------------------------------------------------------------ 構文
/// VBScript はファイル全体を読んでから動くので、構文の誤りがあると1行も動かない。
/// `Option Explicit` の直後に「読めた」を差し込み、本物の bridge.vbs の全体が読めることを確かめる
#[test]
fn whole_script_parses() {
    let Some(b) = bench() else { return };
    let src = String::from_utf8(std::fs::read(repo().join("excel_bridge/bridge.vbs")).unwrap()).unwrap();
    let probe = src.replacen("Option Explicit\r\n", "Option Explicit\r\nWScript.Echo \"PARSED-OK\"\r\nWScript.Quit 0\r\n", 1);
    assert_ne!(src, probe, "bridge.vbs の改行は CRLF");
    std::fs::write(b.at("probe.vbs"), probe).unwrap();
    let out = b.script("probe.vbs", &[]);
    assert!(out.contains("PARSED-OK"), "{out}");
}

// ------------------------------------------------------------------ read
fn cells(sh: &Sheet) -> BTreeMap<(i64, i64), Cell> {
    // 空で既定の書体のセルは書き出されない。日付の文字は CStr の地域設定に依るので種類だけ比べる
    sh.cells
        .iter()
        .filter(|(_, c)| c.kind != 'e' || c.bold != Some(false) || c.color.as_deref() != Some("000000"))
        .map(|(k, c)| (*k, if c.kind == 'd' { Cell { text: String::new(), ..c.clone() } } else { c.clone() }))
        .collect()
}

#[test]
fn read_returns_the_same_grid() {
    let Some(b) = bench() else { return };
    for with_options in [false, true] {
        for code in CODES {
            let (src, out) = (format!("{code}.book"), format!("{code}.read.tsv"));
            b.write(&src, &grid_book_lines(code, &[]));
            b.options("read.opts", None);
            let mut args = vec!["read", &src, &out];
            args.extend(with_options.then_some("read.opts"));
            finished(&b.cscript(&args));
            let got = bridge::parse_read_output(&b.at(&out), code).unwrap();
            let want = grid(code);
            assert_eq!(got.sheets.len(), want.sheets.len());
            for (g, w) in got.sheets.iter().zip(&want.sheets) {
                assert_eq!((&g.name, g.visible, g.used), (&w.name, w.visible, w.used));
                let used = w.visible && !(with_options && rules::sheet_excluded(&w.name));
                assert_eq!(g.read, used, "{code} {}", g.name);
                let (gc, wc) = (cells(g), if used { cells(w) } else { BTreeMap::new() });
                assert!(gc == wc, "{code} {}: 違うセル {:?}", g.name, gc.iter().filter(|(k, v)| wc.get(k) != Some(v)).take(3).collect::<Vec<_>>());
                let set = |m: &[_]| m.iter().copied().collect::<BTreeSet<_>>();
                assert_eq!(set(&g.merges), if used { set(&w.merges) } else { BTreeSet::new() }, "{code} {}", g.name);
            }
        }
    }
}

#[test]
fn steps_shapes_and_failures_are_reported() {
    let Some(b) = bench() else { return };
    // 段の行は「step <TAB> 段 <TAB> Timer」(この差で段の時間を測る)
    b.write("timer.book", &grid_book_lines("7-3-1-1", &[]));
    b.options("timer.opts", None);
    let out = b.cscript(&["read", "timer.book", "timer.tsv", "timer.opts"]);
    let steps: Vec<Vec<&str>> = out.lines().filter(|l| l.starts_with("step\t")).map(|l| l.split('\t').collect()).collect();
    assert_eq!(steps.iter().take(3).map(|s| s[1]).collect::<Vec<_>>(), ["start read", "start excel", "open timer.book"]);
    assert!(steps.iter().any(|s| s[1] == "skip sheet 3/3"));
    assert!(steps.iter().all(|s| s.len() == 3 && s[2].parse::<f64>().is_ok()), "{steps:?}");
    // 図形
    b.write("shapes.book", &grid_book_lines("11-3-1", &[("写真 1", 13, 300.0, 96.0), ("矢印 2", 1, 450.5, 30.25)]));
    finished(&b.cscript(&["read", "shapes.book", "shapes.tsv"]));
    let got = bridge::parse_read_output(&b.at("shapes.tsv"), "x").unwrap();
    assert_eq!(got.sheets[0].shapes.iter().map(|s| (s.index, s.name.as_str(), s.kind, s.top, s.left)).collect::<Vec<_>>(), [(1, "写真 1", 13, 300.0, 96.0), (2, "矢印 2", 1, 450.5, 30.25)]);
    // 中断の合図(読み取り・書き込み)。Excel を閉じてから(fake_calls は Quit で出る)止まる
    std::fs::write(b.at("stop.flag"), "cancel").unwrap();
    b.options("cancel.opts", Some("stop.flag"));
    let out = b.cscript(&["read", "timer.book", "cancel.tsv", "cancel.opts"]);
    assert!(out.contains("FAIL\t10\tcancelled at create cancel.tsv") && out.contains("fake_calls"), "{out}");
    let mut lines = bridge::plan_lines(&plan("7-1-2", Options::default()), None);
    lines.insert(2, "cancel\tstop.flag".into());
    b.write("cancel.plan", &lines);
    let out = b.cscript(&["apply", "cancel.plan", "template.book", "-", "cancel.xlsx", "cancel.res"]);
    assert!(out.contains("FAIL\t10\tcancelled at run plan") && !b.at("cancel.xlsx").exists(), "{out}");
    // 失敗の伝わり方
    let names = "names\t転記結果\t転記ログ\t作業標準".to_string();
    for (lines, want) in [
        (vec![names.clone(), "frobnicate\t1".into()], "FAIL\t7\tunknown plan line: frobnicate"),
        (vec!["names\t転記結果\t転記ログ\t無いシート".into()], "FAIL\t6\ttemplate sheet not found"),
        (vec![names.clone(), "write\tB7\tn\tnot-a-number\t0\t\t".into()], "FAIL\t9\tscript error at plan line 2 (write\tB7"),
    ] {
        b.write("bad.plan", &lines);
        let out = b.cscript(&["apply", "bad.plan", "template.book", "-", "bad.xlsx", "bad.res"]);
        assert!(out.contains(want), "{want}\n{out}");
    }
    assert!(b.cscript(&["read", "no-such.book", "x.tsv"]).contains("FAIL\t3\tfile not found: no-such.book"));
    // プリンターの無い PC で Excel が印刷範囲を断っても、転記は保存まで進み、注意として返る
    b.write("pa.plan", &[names, "printarea\tREFUSE".into(), "write\tB7\ts\t7-1-2\t0\t\t".into()]);
    finished(&b.cscript(&["apply", "pa.plan", "template.book", "-", "pa.xlsx", "pa.res"]));
    let res = bridge::parse_apply_result(&b.at("pa.res")).unwrap();
    assert!(res.warnings.len() == 1 && res.warnings[0].starts_with("printarea: 1004 "), "{:?}", res.warnings);
    assert_eq!(saved_book(&b.at("pa.xlsx"))[0].looks.values["B7"], json!("7-1-2"));
}

// ------------------------------------------------------------------ apply
/// `Options::vba()` で、VBA の実出力と同じシート(値・書体・結合・印刷範囲・改ページ・転記ログ)
#[test]
fn written_sheets_match_the_vba_output() {
    let Some(b) = bench() else { return };
    for code in CODES {
        let (_, _, saved) = b.apply(code, &format!("vba-{code}"), Options::vba(), &[]);
        let (want, e) = expected(code);
        assert_eq!(saved.iter().map(|s| s.name.as_str()).collect::<Vec<_>>(), ["転記結果", "転記ログ"]);
        assert_eq!(saved[0].looks, want, "{code}");
        assert_eq!(saved_log(&saved[1]), e["log"], "{code}");
        assert_eq!(saved[1].cells[&(1, 6)], json!("処理日時"));
    }
}

/// 既定(承認済みの直しあり)で、再現と同じシート
#[test]
fn written_sheets_match_the_replay() {
    let Some(b) = bench() else { return };
    for code in CODES {
        let (plan, _, saved) = b.apply(code, &format!("def-{code}"), Options::default(), &[]);
        assert_eq!(saved[0].looks, Replay::of(&plan).looks(), "{code}");
        assert_eq!(saved_log(&saved[1]), log_rows(&plan), "{code}");
    }
}

#[test]
fn photos_and_shapes_are_pasted_at_the_same_place() {
    let Some(b) = bench() else { return };
    let options = Options { do_photo: true, do_shape: true, ..Options::default() };
    let (plan, result, saved) = b.apply("11-3-1", "shapes", options, &[("写真 1", 13, 300.0, 96.0), ("矢印 2", 1, 450.5, 30.25)]);
    // 偽の Excel は 1 行 15pt
    let want: Vec<(f64, f64)> = plan.ops.iter().filter_map(|op| match op {
        Op::Shape { page_row, top, left, .. } => Some(((page_row - 1) as f64 * 15.0 + top, *left)),
        _ => None,
    }).collect();
    assert_eq!(want.len(), 2);
    assert_eq!(saved[0].shapes, want);
    assert!(result.shapes.len() == 2 && result.shapes.values().all(|v| v == "ok") && result.shape_errors.is_empty());
    assert_eq!(saved_log(&saved[1]), log_rows(&plan));
}

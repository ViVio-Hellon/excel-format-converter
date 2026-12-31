//! 見本(tests/samples/*.json)との照合。見本は 0.2.4(Python 版)の答えで、そのエンジンは
//! VBA の実出力 4 冊と突き合わせてある。**合わないときは見本ではなく、こちらを直す。**

use base64::Engine;
use chrono::NaiveDate;
use format_converter::bridge::{self, BridgeStep, RunOutput};
use format_converter::pyval::py_float;
use format_converter::tenki::model::{Book, Shape};
use format_converter::tenki::placer::{self, plan_transfer};
use format_converter::tenki::rules::{Options, SHEET_TPL};
use format_converter::tenki::{finder, rules, vbafunc, wareki};
use format_converter::timing::{self, Timings};
use format_converter::{jobs, log_view, service, template_xlsx, trace};
use serde_json::{json, Value};
use std::collections::HashMap;
use std::path::{Path, PathBuf};

fn repo() -> PathBuf {
    Path::new(env!("CARGO_MANIFEST_DIR")).parent().unwrap().to_path_buf()
}

fn read_json(p: &Path) -> Value {
    serde_json::from_str(&std::fs::read_to_string(p).unwrap_or_else(|e| panic!("{}: {e}", p.display()))).unwrap()
}

fn sample(name: &str) -> Value {
    read_json(&repo().join("rs/tests/samples").join(name))
}

fn today(d: &Value) -> NaiveDate {
    d["today"].as_str().unwrap().parse().unwrap()
}

fn options(v: &Value) -> Options {
    let b = |k: &str| v[k].as_bool().unwrap();
    Options { do_text: b("do_text"), do_photo: b("do_photo"), do_shape: b("do_shape"), pitch: v["pitch"].as_i64().unwrap(),
              fix_print_area: b("fix_print_area"), fix_page_numbers: b("fix_page_numbers"), keep_system_log: b("keep_system_log") }
}

fn template() -> format_converter::tenki::model::Sheet {
    template_xlsx::read_template(&repo().join("templates_xlsx/原紙_作業標準.xlsx"), SHEET_TPL).unwrap()
}

fn grid(code: &str) -> Book {
    Book::from_json(&read_json(&repo().join("tests/golden/grids").join(format!("{code}.json"))))
}

/// 見本を作ったときと同じ図形を足す
fn with_shapes(mut book: Book) -> Book {
    for (i, sh) in book.sheets.iter_mut().enumerate() {
        let one = |index, name: &str, kind, top, left| Shape { index, name: name.into(), kind, top, left };
        sh.shapes = vec![one(1, &format!("図 {i}"), 13, 12.5, 30.0), one(2, "コメント 1", 4, 0.0, 0.0), one(3, "矢印\t2", 1, 450.1, 1e-7),
                         one(4, "グループ 3", 6, 1234567.0, 0.1), one(5, "ほか", 99, 7.0, 8.25)];
    }
    book
}

fn same_lines(what: &str, got: &[String], want: &Value) {
    let want: Vec<&str> = want.as_array().unwrap().iter().map(|v| v.as_str().unwrap()).collect();
    for (i, (g, w)) in got.iter().zip(&want).enumerate() {
        assert_eq!(g, w, "{what}: {i} 行目");
    }
    assert_eq!(got.len(), want.len(), "{what}: 行数");
}

fn check_plan(what: &str, book: &Book, opt: Options, day: NaiveDate, want: &Value) {
    let plan = match (plan_transfer(book, &template(), opt, day), want.get("error")) {
        (Ok(p), None) => p,
        (Err(e), Some(w)) => return assert_eq!(json!(e), *w, "{what}"),
        (Ok(_), Some(w)) => panic!("{what}: 断るはず: {w}"),
        (Err(e), None) => panic!("{what}: {e}"),
    };
    same_lines(what, &bridge::plan_lines(&plan, None), &want["lines"]);
    assert_eq!(json!(plan.log.rows(&HashMap::new())), want["log"], "{what}: 転記ログ");
    same_lines(&format!("{what}: 途中経過"), &plan.debug, &want["debug"]);
    assert_eq!(json!(plan.new_pages), want["new_pages"], "{what}");
    let pages: Vec<Value> = plan.pages.iter().map(|p| json!([p.sheet, p.page_no, p.how])).collect();
    let want_pages: Vec<Value> = want["pages"].as_array().unwrap().iter().map(|p| json!([p["sheet"], p["page_no"], p["how"]])).collect();
    assert_eq!(pages, want_pages, "{what}");
    let written = want["details"].as_array().unwrap().iter().filter(|d| d["dest_row"].as_i64().unwrap_or(0) != 0).count();
    assert_eq!(plan.details_written as usize, written, "{what}: 明細の数");
}

#[test]
fn real_books_are_placed_the_same() {
    let d = sample("tenki.json");
    for c in d["books"].as_array().unwrap() {
        let code = c["grid"].as_str().unwrap();
        let book = if c["shapes"] == json!(true) { with_shapes(grid(code)) } else { grid(code) };
        check_plan(&format!("{code} {}", c["options"]), &book, options(&c["options"]), today(&d), &c["want"]);
    }
}

#[test]
fn refusals_are_the_same() {
    let d = sample("tenki.json");
    let empty = Book { source: "x".into(), sheets: vec![] };
    let mut blank = template();
    blank.cells.clear();
    let ask = |book: &Book, tpl, opt| plan_transfer(book, tpl, opt, today(&d)).map(|_| ()).unwrap_err();
    let tpl = template();
    let got = [
        ask(&empty, &tpl, Options { pitch: 9, ..Options::default() }),
        ask(&empty, &tpl, Options { do_text: false, ..Options::default() }),
        ask(&empty, &tpl, Options::default()),
        ask(&grid("14-5"), &blank, Options::default()),
    ];
    let want: Vec<&str> = d["errors"].as_array().unwrap().iter().map(|e| e["error"].as_str().unwrap()).collect();
    assert_eq!(got.to_vec(), want);
}

#[test]
fn random_books_are_placed_the_same() {
    let d = sample("tenki_fuzz.json");
    for (i, c) in d["cases"].as_array().unwrap().iter().enumerate() {
        check_plan(&format!("乱数 {i}"), &Book::from_json(&c["grid"]), options(&c["options"]), today(&d), &c["want"]);
    }
}

#[test]
fn small_functions_answer_the_same() {
    let d = sample("units.json");
    let day = today(&d);
    let mut bad = vec![];
    for r in d["text"].as_array().unwrap() {
        let t = r["in"].as_str().unwrap();
        let (a, b) = wareki::convert_to_seireki(t, day);
        let got = json!({"normalize": vbafunc::normalize_for_match(t), "trim": vbafunc::trim(t), "zen": vbafunc::zen_digits_to_han(t),
            "is_numeric": vbafunc::is_numeric(t), "seireki": [a, b], "label": finder::is_label_like(t),
            "blank_date": finder::is_blank_date_placeholder(t), "esc": bridge::esc(t), "unesc": bridge::unesc(t),
            "step_title": jobs::step_title(t), "date": vbafunc::parse_date(t, day).map(|d| d.to_string())});
        for (k, v) in got.as_object().unwrap() {
            if v != &r[k] {
                bad.push(format!("{t:?} {k}: {v} ≠ {}", r[k]));
            }
        }
        if let Some(n) = r["number"].as_f64() {
            if vbafunc::to_number(t) != n {
                bad.push(format!("{t:?} number"));
            }
        }
    }
    let mut each = |key: &str, f: &dyn Fn(&Value) -> Value| {
        for p in d[key].as_array().unwrap() {
            let got = f(&p[0]);
            if got != p[1] {
                bad.push(format!("{key} {}: {got} ≠ {}", p[0], p[1]));
            }
        }
    };
    fn s(v: &Value) -> &str {
        v.as_str().unwrap()
    }
    each("step_title", &|v| json!(jobs::step_title(s(v))));
    each("unesc", &|v| json!(bridge::unesc(s(v))));
    each("col", &|v| json!(placer::col_letter(v.as_i64().unwrap())));
    each("seconds", &|v| json!(timing::seconds_text(v.as_f64().unwrap())));
    each("excluded", &|v| json!(rules::sheet_excluded(s(v))));
    // 見本は Linux の Python のもの。Windows では Python も "x:" をドライブと読み、名前は "y?" だけになる
    let stem = |v: &Value| if cfg!(windows) { s(v).replace("x:y", "x_y") } else { s(v).to_string() };
    each("stem", &|v| json!(service::output_path(Path::new(&stem(v)), Path::new("/nowhere"), "20261002_090507").file_name().unwrap().to_string_lossy()));
    each("screen", &|v| json!(log_view::screen_of(s(v))));
    each("clean_path", &|v| json!(trace::clean_path(s(v))));
    each("summarize", &|v| trace::summarize(v, 0));
    assert!(bad.is_empty(), "{} 件:\n{}", bad.len(), bad.join("\n"));
}

fn run_output(steps: &Value, wall: f64) -> RunOutput {
    let steps = steps.as_array().unwrap().iter().map(|s| BridgeStep { name: s[0].as_str().unwrap().into(), timer: s[1].as_f64(), at: 0.0 }).collect();
    RunOutput { steps, wall_sec: wall, ..Default::default() }
}

#[test]
fn bridge_steps_and_times_are_the_same() {
    let d = sample("bridge.json");
    let mut first = vec![];
    for r in d["runs"].as_array().unwrap() {
        let out = run_output(&r["steps"], r["wall"].as_f64().unwrap());
        assert_eq!(json!(out.durations()), r["durations"]);
        let names = r["names"].as_object().unwrap().iter().map(|(k, v)| (k.parse().unwrap(), v.as_str().unwrap().to_string())).collect();
        let mut t = Timings::default();
        t.rows = timing::bridge_rows(&out.durations(), out.wall_sec, r["phase"].as_str().unwrap(), &names);
        assert_eq!(json!(t.rows.iter().map(|x| json!([x.column, x.label, x.sec])).collect::<Vec<_>>()), r["rows"]);
        assert_eq!(json!(t.to_list()), r["list"]);
        if first.is_empty() {
            first = t.rows;
        }
    }
    for c in d["diagnosis"].as_array().unwrap() {
        let s = |k: &str| c[k].as_str().unwrap().to_string();
        let out = RunOutput { code: c["rc"].as_i64().unwrap() as i32, stdout: s("stdout"), stderr: s("stderr"), ..Default::default() };
        assert_eq!(out.diagnosis(), s("want"));
    }
    let opts: Vec<String> = bridge::read_option_lines(None);
    assert_eq!(json!(opts), d["read_options"]);

    // CSV(バイトまで同じ)
    let dir = tempfile::tempdir().unwrap();
    let started = NaiveDate::from_ymd_opt(2026, 10, 2).unwrap().and_hms_opt(9, 5, 7).unwrap().and_local_timezone(chrono::Local).unwrap().timestamp() as f64;
    let t = Timings { started, finished: started + 65.25, rows: first, sheets_read: 2, sheets_skipped: 1, cells_read: 345 };
    let one = timing::Outcome { outcome: "成功", source: "7-1-2_\"押し\",加工.xls", old_pages: 3, new_pages: 4, shapes: 5, version: "9.9.9" };
    timing::write_csv(dir.path(), &t, &one).unwrap();
    let p = timing::write_csv(dir.path(), &t, &timing::Outcome { outcome: "失敗", source: "x.xls", version: "9.9.9", ..Default::default() }).unwrap();
    assert_eq!(p.file_name().unwrap().to_string_lossy(), d["csv"]["name"].as_str().unwrap().replace("{PC}", &trace::pc_name()));
    let want = base64::engine::general_purpose::STANDARD.decode(d["csv"]["b64"].as_str().unwrap()).unwrap();
    assert_eq!(std::fs::read_to_string(p).unwrap(), String::from_utf8(want).unwrap());
}

#[test]
fn template_is_read_the_same() {
    let d = sample("bridge.json");
    let sh = template();
    let mut cells: Vec<_> = sh.cells.iter().collect();
    cells.sort_by_key(|c| *c.0);
    let mut got: Vec<Value> = cells.iter().map(|((r, c), x)| json!([r, c, x.kind.to_string(), x.text])).collect();
    got.push(json!(["used", sh.used.0, sh.used.1, sh.used.2, sh.used.3]));
    assert_eq!(json!(got), d["template"]);

    let dir = tempfile::tempdir().unwrap();
    for c in d["bad_templates"].as_array().unwrap() {
        let p = dir.path().join(c["name"].as_str().unwrap());
        if let Some(b) = c["b64"].as_str() {
            std::fs::write(&p, base64::engine::general_purpose::STANDARD.decode(b).unwrap()).unwrap();
        }
        let got: Vec<String> = format_converter::settings::template_problems(&p).iter().map(|x| x.replace(&dir.path().display().to_string(), "{DIR}").replace("{DIR}\\", "{DIR}/")).collect();
        assert_eq!(json!(got), c["want"], "{}", c["name"]);
    }
}

#[test]
fn floats_are_written_like_python() {
    for (f, want) in [(1.0, "1.0"), (1e-7, "1e-07"), (1e16, "1e+16"), (450.1, "450.1"), (0.1 + 0.2, "0.30000000000000004")] {
        assert_eq!(py_float(f), want);
    }
}

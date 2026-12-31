//! 画面と API の見本(tests/samples/http.json = 0.2.4 = Python 版の答え)との照合。
//!
//! 同じ順に同じ要求を送り、状態・ヘッダー・本文と、あとに残ったファイルを比べる。Excel は tests/fake_cscript が演じる。
//! 揃えるのは、動かすたびに変わる値(番号・時刻・かかった時間・版)だけ。わざと変えた所は `on_purpose` に並べる。
#![cfg(unix)]

use axum::body::Body;
use axum::http::Request;
use format_converter::{app_main, control, jobs, logging, web};
use regex::Regex;
use serde_json::Value;
use std::path::{Path, PathBuf};
use std::sync::atomic::Ordering;
use std::sync::Arc;
use std::time::Duration;
use tower::ServiceExt;

const TOKEN: &str = "test-token-abc123";

fn repo() -> PathBuf {
    Path::new(env!("CARGO_MANIFEST_DIR")).parent().unwrap().to_path_buf()
}

fn read_json(name: &str) -> Value {
    serde_json::from_str(&std::fs::read_to_string(repo().join("rs/tests/samples").join(name)).unwrap()).unwrap()
}

/// 動かすたびに変わる値を揃える
fn steady(text: &str) -> String {
    let rules = [
        (r#""(pid|port|uptime_sec|elapsed_sec|sec|ms|total_sec|started_at|finished_at|proc_started)":(\s?)-?[0-9.e+-]+"#, r#""$1":${2}#"#),
        (r#""(rid|id|job|sid|screen_id)":(\s?)"[0-9a-f]{8,32}""#, r#""$1":${2}"ID""#),
        (r#"(data-screen-id|data-screen|screen-id"? content)="[0-9a-f-]{32,36}""#, r#"$1="ID""#),
        (r#"("t":\s?")2[0-9T:.-]+"#, "${1}T"),
        (r"uploads/[0-9a-f]{8}", "uploads/ID"),
        // 始めた直後の段は、処理のほうがどこまで進んだかで変わる
        (r#""message":"[^"]*","ok":false,"pct":\d,"running":true,(.*?)"steps_total":\d"#, r#""message":"M","ok":false,"pct":0,"running":true,$1"steps_total":0"#),
        (r"\{TODAY\}_\d{6}", "{TODAY}_HHMMSS"),
        (r"\d{4}/\d{2}/\d{2} \d{2}:\d{2}:\d{2},(.*),0\.[23]\.[04]", "WHEN,$1,VER"),
        // 中断は、読んでいる途中のどこで合図を見たかで変わる
        (r"(?m)^WHEN,中断,(.*?),[0-9.]+,(.*?,.*?),[0-9.]+,", "WHEN,中断,$1,#,$2,#,"),
        // 転記時間.csv の合計秒と、こちらで測る欄(原紙の確認・配置計画)
        (r"(?m)^WHEN,([^,]*),([^,]*),[0-9.]+,((?:[0-9.]+,){4})[0-9.]+,[0-9.]+,((?:[0-9.]+,){5})[0-9.]+,", "WHEN,$1,$2,#,$3#,#,$4#,"),
        (r"/ (?:\d+分)?[0-9.]+秒", "/ #秒"),
        (r"2\d{3}/\d{2}/\d{2} \d{2}:\d{2}:\d{2}", "WHEN"),
        (r"\b\d{2}/\d{2} \d{2}:\d{2}(:\d{2})?", "WHEN"),
        (r"0\.2\.4|0\.3\.0", "VER"),
    ];
    rules.iter().fold(text.to_string(), |t, (re, to)| Regex::new(re).unwrap().replace_all(&t, *to).into_owned())
}

/// 読めるように \uXXXX を戻す(形は別に確かめる)
fn readable(text: &str) -> String {
    Regex::new(r"\\u([0-9a-f]{4})").unwrap().replace_all(text, |c: &regex::Captures| char::from_u32(u32::from_str_radix(&c[1], 16).unwrap()).unwrap_or('?').to_string()).into_owned()
}

/// わざと変えた所。「いまの状態」の Python の行は、このアプリの行に替わった
fn on_purpose(text: &str) -> String {
    let rules = [
        // エラーの記録: Python の呼び出しの並び(tb)は Rust には無い
        (r#"(?m)"tb": \[("Traceback.*)?\]\}\}$"#, "TB"),
        (r#"\{"detail":\s?"[^"]*",\s?"label":\s?"(Python|このアプリ)",\s?"level":\s?"ok",\s?"value":\s?"[^"]*"\}"#, "APP"),
        (r#"(?s)<b>(Python|このアプリ)</b>.*?</div>"#, "APP"),
    ];
    rules.iter().fold(text.to_string(), |t, (re, to)| Regex::new(re).unwrap().replace_all(&t, *to).into_owned())
}

fn first_gap(got: &str, want: &str) -> String {
    let at = got.char_indices().zip(want.chars()).find(|((_, a), b)| a != b).map(|((i, _), _)| i).unwrap_or(got.len().min(want.len()));
    let cut = |t: &str| {
        let mut a = at.min(t.len()).saturating_sub(90);
        while !t.is_char_boundary(a) {
            a -= 1;
        }
        t[a..].chars().take(240).collect::<String>()
    };
    format!("\n  いま  : …{}\n  見本  : …{}", cut(got), cut(want))
}

/// 見本と同じ読み方: UTF-16(BOM つき)か UTF-8。どちらでもなければ base64
fn decode(raw: &[u8]) -> String {
    use base64::Engine;
    if raw.starts_with(&[0xff, 0xfe]) {
        let units: Vec<u16> = raw[2..].chunks(2).map(|c| u16::from_le_bytes([c[0], c[1]])).collect();
        return String::from_utf16(&units).unwrap().replace("\r\n", "\n");
    }
    String::from_utf8(raw.to_vec()).unwrap_or_else(|_| base64::engine::general_purpose::STANDARD.encode(raw))
}

fn quote(url: &str) -> String {
    url.bytes().map(|b| if b.is_ascii_alphanumeric() || b"/?&=%-._~".contains(&b) { (b as char).to_string() } else { format!("%{b:02X}") }).collect()
}

fn files_under(dir: &Path, out: &mut Vec<PathBuf>) {
    for e in std::fs::read_dir(dir).unwrap().flatten() {
        let p = e.path();
        if p.is_dir() { files_under(&p, out) } else { out.push(p) }
    }
}

#[tokio::test(flavor = "multi_thread")]
async fn screens_and_api_answer_the_same() {
    let tmp = tempfile::tempdir().unwrap();
    let root = tmp.path().display().to_string();
    let app = repo().display().to_string();
    for (k, _) in std::env::vars().filter(|(k, _)| k.starts_with("FORMAT_CONVERTER_") || k == "XDG_DATA_HOME") {
        std::env::remove_var(k);
    }
    for (k, v) in [("TZ", "Asia/Tokyo"), ("COMPUTERNAME", "TESTPC"), ("USERNAME", "tester"), ("FAKE_EXCEL_DELAY", "0"), ("FORMAT_CONVERTER_LOCAL_DIR", &format!("{root}/local")),
                   ("PATH", &format!("{app}/tests/fake_cscript:{}", std::env::var("PATH").unwrap()))] {
        std::env::set_var(k, v);
    }
    let day = chrono::Local::now().format("%Y%m%d").to_string();
    let fill = |s: &str| s.replace("{ROOT}", &root).replace("{APP}", &app).replace("{TODAY}", &day);
    let back = |s: &str| s.replace(&root, "{ROOT}").replace(&app, "{APP}").replace(&day, "{TODAY}");
    // 見本を取った PC の名前(vm)と家のフォルダ(/root)に読み替える
    let (host, home) = (logging::host_name(), format!("\"{}\"", std::env::var("HOME").unwrap()));
    let here = |s: &str| s.replace(&home, "\"/root\"").replace(&format!(">{host}<"), ">vm<").replace(&format!("\"pc_name\":\"{host}\""), "\"pc_name\":\"vm\"");
    let write = |f: &Value| {
        let p = PathBuf::from(fill(f["path"].as_str().unwrap()));
        std::fs::create_dir_all(p.parent().unwrap()).unwrap();
        match f["copy"].as_str() {
            Some(from) => { std::fs::copy(fill(from), &p).unwrap(); }
            None => std::fs::write(&p, fill(f["text"].as_str().unwrap_or(""))).unwrap(),
        }
        if let Some(t) = f["mtime"].as_u64() {
            std::fs::File::options().write(true).open(&p).unwrap().set_modified(std::time::UNIX_EPOCH + Duration::from_secs(t)).unwrap();
        }
    };
    let scenario = read_json("http_scenario.json");
    scenario["files"].as_array().unwrap().iter().for_each(&write);

    let base = app_main::prepare("browser");
    let state = web::build_state(base.conf, TOKEN.into(), 8753, base.settings, Arc::default());
    app_main::start_records(&state, &base.log_state, "browser");
    *state.stage.lock().unwrap() = ("起動完了".into(), "done".into());
    state.ready.store(true, Ordering::SeqCst);
    let router = web::router(state);
    let _ = control::launcher();

    let want = read_json("http.json");
    let mut answers = want["answers"].as_array().unwrap().iter();
    let mut bad = vec![];
    let show = |t: &str| on_purpose(&steady(&readable(&back(t))));
    for step in scenario["steps"].as_array().unwrap() {
        if step.get("write").is_some() {
            write(&step["write"]);
            continue;
        }
        if step["wait"] == "job" {
            while jobs::running().is_some() {
                tokio::time::sleep(Duration::from_millis(20)).await;
            }
            continue;
        }
        if let Some(sec) = step["wait"].as_f64() {
            tokio::time::sleep(Duration::from_secs_f64(sec)).await;
            continue;
        }
        let url = step["url"].as_str().unwrap();
        let method = step["method"].as_str().unwrap_or("GET");
        let mut req = Request::builder().method(method).uri(quote(&fill(url)));
        let default = serde_json::json!({"X-Tool-Token": TOKEN});
        let headers = step.get("headers").unwrap_or(&default).as_object().unwrap();
        if !headers.keys().any(|k| k.eq_ignore_ascii_case("host")) {
            req = req.header("Host", "localhost");
        }
        for (k, v) in headers {
            req = req.header(k, v.as_str().unwrap());
        }
        let mut body: Vec<u8> = vec![];
        if let Some(j) = step.get("json") {
            req = req.header("Content-Type", "application/json");
            // 見本を取ったときの送り手は、鍵を並べ替えて送っていた
            let sorted: std::collections::BTreeMap<&String, &Value> = j.as_object().unwrap().iter().collect();
            body = fill(&serde_json::to_string(&sorted).unwrap()).into_bytes();
        } else if let Some(b) = step["body"].as_str() {
            body = b.into();
        } else if let Some(form) = step["form"].as_object() {
            req = req.header("Content-Type", "multipart/form-data; boundary=XX");
            for (k, v) in form {
                body.extend(format!("--XX\r\nContent-Disposition: form-data; name=\"{k}\"").bytes());
                match v.as_str() {
                    Some(t) => body.extend(format!("\r\n\r\n{t}\r\n").bytes()),
                    None => {
                        body.extend(format!("; filename=\"{}\"\r\nContent-Type: application/octet-stream\r\n\r\n", v["name"].as_str().unwrap()).bytes());
                        body.extend(std::fs::read(fill(v["file"].as_str().unwrap())).unwrap());
                        body.extend(b"\r\n");
                    }
                }
            }
            body.extend(b"--XX--\r\n");
        }
        let res = router.clone().oneshot(req.body(Body::from(body)).unwrap()).await.unwrap();
        let w = answers.next().unwrap();
        let name = format!("{method} {url}");
        if res.status().as_u16() as u64 != w["status"].as_u64().unwrap() {
            bad.push(format!("{name}: 状態 {} ≠ {}", res.status().as_u16(), w["status"]));
        }
        let status = res.status().as_u16();
        // 本文を持たない・画面が読まない応答(移動・メソッド違い)は、状態だけを比べる
        let bare = matches!(status, 204 | 302 | 405);
        for (k, v) in w["headers"].as_object().unwrap() {
            let got = res.headers().get(k).and_then(|v| v.to_str().ok());
            if got != v.as_str() && !(bare && k == "Content-Type") {
                bad.push(format!("{name}: {k} {got:?} ≠ {v}"));
            }
        }
        let raw = axum::body::to_bytes(res.into_body(), usize::MAX).await.unwrap();
        if bare || url.starts_with("/static/") {
            continue;
        }
        let got = String::from_utf8(raw.to_vec()).unwrap();
        let want_body = w["body"].as_str().unwrap();
        if got.is_ascii() != want_body.is_ascii() {
            bad.push(format!("{name}: ASCII だけの書き方が違う"));
        }
        let (g, w) = (show(&here(&got)), show(want_body));
        if g != w {
            bad.push(format!("{name}: 本文{}", first_gap(&g, &w)));
        }
    }

    // あとに残ったファイル
    let mut found = vec![];
    files_under(tmp.path(), &mut found);
    let name_of = |rel: &str| steady(&back(rel));
    let mut got: std::collections::BTreeMap<String, String> = found
        .iter()
        .map(|p| (name_of(&p.strip_prefix(tmp.path()).unwrap().display().to_string()), p))
        .filter(|(n, _)| !n.ends_with(".log") && !n.contains("uploads") && !n.starts_with("local/runtime/"))
        .map(|(n, p)| (n, decode(&std::fs::read(p).unwrap())))
        .collect();
    for (name, text) in want["files"].as_object().unwrap() {
        let name = name_of(name);
        let Some(g) = got.remove(&name) else {
            bad.push(format!("残ったファイルが足りない: {name}"));
            continue;
        };
        // 起動の 1 行は中身が変わる(python → runtime)。順番が前後する 1 行(処理の終わりと状態の要求)は集まりとして比べる
        let lines = |t: &str| {
            let v: Vec<String> = show(t).lines().filter(|l| !l.contains(r#""ev": "app.start""#)).map(String::from).collect();
            v
        };
        let (g, w) = (lines(&g), lines(text.as_str().unwrap()));
        if name.ends_with(".jsonl") {
            let only = |a: &[String], b: &[String]| a.iter().filter(|x| !b.contains(x)).cloned().collect::<Vec<_>>();
            let (more, less) = (only(&g, &w), only(&w, &g));
            if g.len() != w.len() || !more.is_empty() || !less.is_empty() {
                bad.push(format!("{name}: {} 行 / {} 行\n  いまだけ: {}\n  見本だけ: {}", g.len(), w.len(), more.join("\n    "), less.join("\n    ")));
            }
            continue;
        }
        for (a, b) in g.iter().zip(&w).filter(|(a, b)| a != b).take(3) {
            bad.push(format!("{name}{}", first_gap(a, b)));
        }
        if g.len() != w.len() {
            bad.push(format!("{name}: {} 行 ≠ {} 行", g.len(), w.len()));
        }
    }
    for name in got.keys() {
        bad.push(format!("余分なファイル: {name}"));
    }
    assert!(bad.is_empty(), "{} 件\n{}", bad.len(), bad.join("\n"));
}

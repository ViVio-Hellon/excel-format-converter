//! 設定画面に渡す値と、保存。判断はここで済ませ、画面は並べるだけ。
//!
//! 面(タブ): いまの状態 / ファイルと既定 / 記録 / この端末。
//! VBA では原紙はマクロブックの中、説明書の場所と行間隔の既定はコードの定数だった。

use crate::app_config::{app_root, asset, AppConfig, TEMPLATE_REL};
use crate::pyval::{int_of, name_of, str_or_empty, strip};
use crate::tenki::placer::validate_template;
use crate::tenki::rules::{DEFAULT_PITCH, PITCH_CHOICES, SHEET_TPL};
use crate::user_settings::UserSettings;
use crate::web::{call, error_reply, jsonify, render, shell_context, AppState, Shared};
use crate::{bridge, logging, paths, trace};
use axum::body::Bytes;
use axum::extract::State;
use axum::http::{HeaderMap, StatusCode};
use axum::response::Response;
use minijinja::context;
use serde_json::{json, Map, Value};
use std::path::{Path, PathBuf};

const OK: &str = "ok";
const WARN: &str = "warn";
const NG: &str = "ng";
const LEVELS: [(&str, &str); 4] = [("info", "情報"), (OK, "問題なし"), (WARN, "要確認"), (NG, "足りません")];
const TABS: [(&str, &str); 4] = [("status", "いまの状態"), ("files", "ファイルと既定"), ("log", "記録"), ("terminal", "この端末")];
const DEFAULT_TAB: &str = "status";
const MAX_LOG_KEEP_DAYS: i64 = 3650;
const DEFAULT_LOG_KEEP_DAYS: i64 = 90;

/// 説明書(VBA: PATH_説明書 & "作業標準転記_説明書.html")
const DEFAULT_MANUAL: &str = r"\\nlmfangyshrd\各課共有\0130_日軽稲沢\梱包課\AIM\【■】_参照用ファイル\説明書\作業標準転記_説明書.html";

// 利用者設定の鍵
/// 原紙 .xlsx(空なら同梱の原紙)
pub const KEY_TEMPLATE: &str = "template_path";
/// 出力フォルダ(空ならローカル領域 output)
pub const KEY_OUTPUT_DIR: &str = "output_dir";
/// 旧書式ブックを探し始めるフォルダ(参照…の起点)
pub const KEY_SOURCE_DIR: &str = "source_dir";
/// 説明書 HTML
pub const KEY_MANUAL: &str = "manual_path";
/// 既定の行間隔(1〜7。2 = 1行空け)
pub const KEY_PITCH: &str = "step_row_pitch";
/// 記録を残す日数
pub const KEY_LOG_KEEP_DAYS: &str = "log_keep_days";
/// 記録の置き場所(空ならローカル領域)
pub const KEY_LOG_DIR: &str = "log_dir";

/// 断り: (種類, 文言, 項目)
pub struct Refusal {
    pub code: &'static str,
    pub message: String,
    pub field: &'static str,
}

fn refuse<T>(field: &'static str, message: String) -> Result<T, Refusal> {
    Err(Refusal { code: "bad_input", message, field })
}

fn show(p: &Path) -> String {
    p.display().to_string()
}

/// 相対はアプリのフォルダ基準
pub fn resolve(text: &str) -> PathBuf {
    paths::resolve_dir(text, &app_root())
}

// ------------------------------------------------------------------ いまの設定値
pub fn template_path(st: &AppState) -> PathBuf {
    match st.settings.get_str(KEY_TEMPLATE).as_str() {
        "" => asset(&st.conf, TEMPLATE_REL),
        t => resolve(t),
    }
}

pub fn default_output_dir(conf: &AppConfig) -> PathBuf {
    conf.local_dir("output")
}

pub fn output_dir(st: &AppState) -> PathBuf {
    match st.settings.get_str(KEY_OUTPUT_DIR).as_str() {
        "" => default_output_dir(&st.conf),
        t => resolve(t),
    }
}

pub fn source_dir(st: &AppState) -> String {
    st.settings.get_str(KEY_SOURCE_DIR)
}

pub fn manual_path(st: &AppState) -> String {
    Some(st.settings.get_str(KEY_MANUAL)).filter(|t| !t.is_empty()).unwrap_or_else(|| DEFAULT_MANUAL.into())
}

pub fn pitch_in_range(n: i64) -> bool {
    (1..=PITCH_CHOICES.len() as i64).contains(&n)
}

pub fn default_pitch(st: &AppState) -> i64 {
    st.settings.get_int(KEY_PITCH, DEFAULT_PITCH).filter(|n| pitch_in_range(*n)).unwrap_or(DEFAULT_PITCH)
}

pub fn log_keep_days(settings: &UserSettings) -> i64 {
    settings.get_int(KEY_LOG_KEEP_DAYS, DEFAULT_LOG_KEEP_DAYS).unwrap_or(DEFAULT_LOG_KEEP_DAYS).max(0)
}

// ------------------------------------------------------------------ 確かめる
/// Excel が登録されているか(Windows のレジストリ)。分からなければ None
fn excel_installed() -> Option<bool> {
    #[cfg(windows)]
    {
        use windows_sys::Win32::System::Registry::{RegCloseKey, RegOpenKeyExW, HKEY_CLASSES_ROOT, KEY_READ};
        let name: Vec<u16> = "Excel.Application\\CLSID\0".encode_utf16().collect();
        let mut key = std::ptr::null_mut();
        let found = unsafe { RegOpenKeyExW(HKEY_CLASSES_ROOT, name.as_ptr(), 0, KEY_READ, &mut key) } == 0;
        if found {
            unsafe { RegCloseKey(key) };
        }
        return Some(found);
    }
    #[cfg(not(windows))]
    None
}

/// 原紙として使えるか(主要ラベル7か所)。だめな理由の並び
pub fn template_problems(path: &Path) -> Vec<String> {
    match crate::template_xlsx::read_template(path, SHEET_TPL) {
        Ok(sheet) => validate_template(&sheet),
        Err(e) => vec![e.message],
    }
}

fn exe_path() -> String {
    std::env::current_exe().map(|p| show(&p)).unwrap_or_default()
}

/// 起動時のログに残す (見出し, よいか, 中身)
pub fn startup_checks(st: &AppState) -> Vec<(&'static str, bool, String)> {
    let cs = bridge::cscript_path();
    let xl = excel_installed();
    let tpl = template_path(st);
    let problems = template_problems(&tpl);
    let out = output_dir(st);
    let why = logging::probe_writable(&out);
    vec![
        ("実行ファイル", true, exe_path()),
        ("cscript.exe", cs.is_ok(), cs.map(|p| show(&p)).unwrap_or_else(|_| "見つかりません(Windows でだけ動きます)".into())),
        ("Excel", xl != Some(false), match xl { Some(true) => "入っています", Some(false) => "見つかりません", None => "確かめられません(Windows 以外)" }.into()),
        ("原紙", problems.is_empty(), if problems.is_empty() { show(&tpl) } else { problems.join("; ") }),
        ("出力フォルダ", why.is_empty(), if why.is_empty() { show(&out) } else { why }),
    ]
}

fn check(label: &str, value: impl Into<String>, level: &str, detail: impl Into<String>) -> Value {
    json!({"label": label, "value": value.into(), "level": level, "detail": detail.into()})
}

fn rank(level: &str) -> usize {
    LEVELS.iter().position(|l| l.0 == level).unwrap_or(0)
}

fn level_label(level: &str) -> &'static str {
    LEVELS[rank(level)].1
}

fn section(title: &str, mark: &str, checks: Vec<Value>, action: Value) -> Value {
    let worst = checks.iter().filter_map(|c| c["level"].as_str()).max_by_key(|l| rank(l)).unwrap_or("info").to_string();
    let tone = if worst == NG || worst == WARN { worst.as_str() } else { OK };
    json!({"title": title, "mark": mark, "checks": checks, "action": action, "level": worst, "badge_tone": tone, "label": level_label(&worst)})
}

fn status_sections(st: &AppState) -> Vec<Value> {
    let (cs, cs_detail) = match bridge::cscript_path() {
        Ok(p) => (true, show(&p)),
        Err(_) => (false, "書式変換は Excel の入った Windows でだけ動きます。".into()),
    };
    let (xl, xl_level) = match excel_installed() {
        Some(true) => ("あり", OK),
        Some(false) => ("なし", NG),
        None => ("不明", WARN),
    };
    let tools = section("Excel を動かす道具", "道", vec![
        check("このアプリ", "Rust(Python は使いません)", OK, exe_path()),
        check("cscript.exe", if cs { "あり" } else { "なし" }, if cs { OK } else { NG }, cs_detail),
        check("Excel", xl, xl_level, "旧書式(.xls)の読み取りと新書式への書き込みに使います。"),
    ], Value::Null);
    let tpl = template_path(st);
    let problems = template_problems(&tpl);
    let good = problems.is_empty();
    let out = output_dir(st);
    let why = logging::probe_writable(&out);
    let man = manual_path(st);
    let found = Path::new(&man).is_file();
    let files = section("原紙と出力先", "紙", vec![
        check("原紙", name_of(&tpl), if good { OK } else { NG }, if good { format!("{}(主要ラベル7か所を確認しました)", show(&tpl)) } else { problems.join("; ") }),
        check("出力フォルダ", show(&out), if why.is_empty() { OK } else { NG }, if why.is_empty() { "書き込めます".into() } else { why }),
        check("説明書", name_of(Path::new(&man)), if found { OK } else { WARN }, if found { man.clone() } else { format!("見つかりません: {man}") }),
    ], json!({"label": "ファイルと既定を直す", "tab": "files"}));
    vec![tools, files]
}

/// 記録の置き場所・残す日数・今日の問題の数
fn log_state(st: &AppState) -> Value {
    let text = st.settings.get_str(KEY_LOG_DIR);
    let wanted = logging::resolve_dir(&text, &app_root());
    let actual = logging::current_dir();
    let writable = logging::probe_writable(&actual).is_empty();
    let mut state = json!({"level": if writable { OK } else { NG }, "text": if writable { "書けます" } else { "書けません" }});
    let mut problem = String::new();
    if wanted != actual {
        problem = format!("設定の場所({})に書けないため、既定の場所に書いています。", show(&wanted));
        state = json!({"level": WARN, "text": "既定の場所に書いています"});
    }
    let today = trace::read(1, true, 2000);
    let count = |lv: &str| today.iter().filter(|r| r.get("lv").and_then(Value::as_str) == Some(lv)).count();
    json!({"dir": text, "dir_real": show(&actual), "dir_default": show(&logging::default_dir()), "dir_state": state,
           "problem": problem, "keep_days": log_keep_days(&st.settings), "pc": trace::pc_name(), "file": name_of(&trace::file_for_today()),
           "text_file": name_of(&logging::log_path_for_today()), "errors_today": count("ERROR"), "warns_today": count("WARN"),
           "can_open": cfg!(windows)})
}

fn terminal(st: &AppState) -> Value {
    let env = |k: &str| std::env::var(k).ok().filter(|v| !v.is_empty());
    json!({"pc_name": logging::host_name(), "user": env("USERNAME").or_else(|| env("USER")).unwrap_or_default(),
           "version": st.conf.version_label(), "app_root": show(&app_root()), "local_root": show(&st.conf.local_root()),
           "log_dir": show(&logging::current_dir()), "config_path": show(st.settings.path())})
}

/// 相対で書いてあるときの、実際の場所
fn real(text: &str) -> String {
    if paths::is_relative_setting(text) { show(&resolve(text)) } else { String::new() }
}

pub fn state(st: &AppState) -> Value {
    let sections = status_sections(st);
    let log = log_state(st);
    let mut badges = Map::new();
    let worst = sections.iter().filter_map(|s| s["level"].as_str()).max_by_key(|l| rank(l)).unwrap_or(OK);
    if worst == NG || worst == WARN {
        badges.insert("status".into(), json!({"level": worst, "text": level_label(worst)}));
    }
    if log["errors_today"] != json!(0) {
        badges.insert("log".into(), json!({"level": NG, "text": format!("今日のエラー {}", log["errors_today"])}));
    }
    let labels: Map<String, Value> = LEVELS.iter().map(|(k, v)| (k.to_string(), json!(v))).collect();
    let (template, out) = (st.settings.get_str(KEY_TEMPLATE), st.settings.get_str(KEY_OUTPUT_DIR));
    json!({
        "sections": sections, "level_label": labels,
        "template": template, "template_real": real(&template), "template_default": show(&asset(&st.conf, TEMPLATE_REL)),
        "output_dir": out, "output_dir_real": real(&out), "output_dir_default": show(&default_output_dir(&st.conf)),
        "source_dir": source_dir(st), "manual": st.settings.get_str(KEY_MANUAL), "manual_default": DEFAULT_MANUAL,
        "pitch": default_pitch(st), "pitch_choices": PITCH_CHOICES,
        "log": log, "terminal": terminal(st), "tabs": TABS, "default_tab": DEFAULT_TAB, "tab_badges": badges,
    })
}

// ------------------------------------------------------------------ 保存
/// 本文に入っている項目だけを保存する。書けない・読めない場所は保存しない
fn save(st: &AppState, body: &Map<String, Value>) -> Result<&'static str, Refusal> {
    let text = |k: &str| body.get(k).map(|v| strip(&str_or_empty(v)).to_string());
    let int = |k: &str| body.get(k).map(|v| int_of(v).and_then(|n| i64::try_from(n).ok()));
    if let Some(t) = text("template") {
        if !t.is_empty() {
            let problems = template_problems(&resolve(&t));
            if !problems.is_empty() {
                return refuse("template", format!("原紙として使えません: {}", problems.join("; ")));
            }
        }
        st.settings.save(KEY_TEMPLATE, json!(t));
    }
    if let Some(t) = text("output_dir") {
        let folder = if t.is_empty() { default_output_dir(&st.conf) } else { resolve(&t) };
        let why = logging::probe_writable(&folder);
        if !why.is_empty() {
            return refuse("output_dir", format!("出力フォルダに書き込めません: {}({why})", show(&folder)));
        }
        st.settings.save(KEY_OUTPUT_DIR, json!(t));
    }
    if let Some(t) = text("source_dir") {
        st.settings.save(KEY_SOURCE_DIR, json!(t));
    }
    if let Some(t) = text("manual") {
        st.settings.save(KEY_MANUAL, json!(t));
    }
    if let Some(n) = int("pitch") {
        let Some(n) = n.filter(|n| pitch_in_range(*n)) else {
            return refuse("pitch", "行間隔は「空けなし」〜「6行空け」から選んでください。".into());
        };
        st.settings.save(KEY_PITCH, json!(n));
    }
    if let Some(n) = int("log_keep_days") {
        let Some(n) = n.filter(|n| (0..=MAX_LOG_KEEP_DAYS).contains(n)) else {
            return refuse("log_keep_days", format!("残す日数は 0〜{MAX_LOG_KEEP_DAYS} の整数で入れてください(0 = 消さない)。"));
        };
        st.settings.save(KEY_LOG_KEEP_DAYS, json!(n));
    }
    if let Some(t) = text("log_dir") {
        save_log_dir(st, &t)?;
    }
    Ok("設定を保存しました。")
}

/// 記録の置き場所を変える。書けるのを確かめてから
fn save_log_dir(st: &AppState, text: &str) -> Result<(), Refusal> {
    let target = logging::resolve_dir(text, &app_root());
    let before = logging::current_dir();
    if target != before {
        let writable = |why: String| if why.is_empty() { Ok(()) } else { refuse("log_dir", format!("記録の置き場所に書き込めません: {}({why})", show(&target))) };
        let moved = |msg: String| trace::event("log.moved", &msg, "INFO", Some(json!({"from": show(&before), "to": show(&target)})), &[]);
        writable(logging::probe_writable(&target))?;
        moved(format!("記録の置き場所を {} に移します", show(&target)));
        writable(logging::set_dir(&target))?;
        moved(format!("記録の置き場所を {} から移しました", show(&before)));
    }
    st.settings.save(KEY_LOG_DIR, json!(text));
    Ok(())
}

// ------------------------------------------------------------------ 画面と API
pub async fn page(State(st): State<Shared>, headers: HeaderMap) -> Response {
    call(move || {
        let s = state(&st);
        let badge = s["tab_badges"]["status"]["text"].as_str().unwrap_or("").to_string();
        let v = minijinja::Value::from_serialize(&s);
        let ctx = context! { state => v, view => v, tabs => TABS, default_tab => DEFAULT_TAB, tab_badges => minijinja::Value::from_serialize(&s["tab_badges"]) };
        render(&st, "settings.html", context! { ..ctx, ..shell_context(&st, "settings", &headers, &badge) })
    })
    .await
}

pub async fn api_state(State(st): State<Shared>) -> Response {
    call(move || jsonify(StatusCode::OK, &state(&st))).await
}

pub async fn api_save(State(st): State<Shared>, headers: HeaderMap, body: Bytes) -> Response {
    call(move || {
        let body = crate::web::body_json(&headers, &body);
        let done = save(&st, &body);
        let (msg, level) = match &done {
            Ok(m) => (m.to_string(), "INFO"),
            Err(r) => (r.message.clone(), "WARN"),
        };
        trace::event("settings.save", &msg, level, Some(Value::Object(body)), &[]);
        if let Err(r) = done {
            return error_reply(StatusCode::BAD_REQUEST, r.code, &r.message, Some(r.field));
        }
        let mut out = state(&st);
        out["message"] = json!(msg);
        jsonify(StatusCode::OK, &out)
    })
    .await
}

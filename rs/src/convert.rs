//! 書式変換の画面と API(VBA frmMode)。
//!
//! - 転記実行(btnRun_Click → Main_Transfer): 長い処理として走らせる。「中断」を受け付ける(VBA には無い)
//! - 出力の一覧・Excel で開く・フォルダを開く(VBA はマクロブックのシートに出していた)
//! - 出力の削除(btnDelete_Click → DeleteTransferredSheets、D7: 出力フォルダのファイルを選んで消す)
//! - 説明書(btnManual_Click → OpenManual)

use crate::pyval::{int_of, name_of, str_of, str_or_empty, strip, suffix_of, truthy};
use crate::service::{self, safe_name, BAD_NAME, OUTPUT_PREFIX, OUTPUT_SUFFIX};
use crate::settings::{self, Refusal};
use crate::tenki::rules::{Options, PITCH_CHOICES, SHEET_TPL};
use crate::web::{body_json, call, error_reply, jsonify, render, shell_context, AppState, Shared};
use crate::{jobs, logging, paths, trace};
use axum::body::Bytes;
use axum::extract::{Multipart, State};
use axum::http::{HeaderMap, StatusCode, Uri};
use axum::response::Response;
use minijinja::context;
use serde_json::{json, Map, Value};
use std::path::{Path, PathBuf};
use std::time::Duration;

pub const SOURCE_SUFFIXES: [&str; 3] = [".xls", ".xlsx", ".xlsm"];
pub const JOB_KIND: &str = "convert";
const OUTPUT_LIMIT: usize = 50;
const UPLOAD_KEEP: Duration = Duration::from_secs(24 * 3600);

/// 済んだこと(画面に出す文言と、始めた処理)
struct Done {
    message: String,
    job: Option<Value>,
}

type Reply = Result<Done, Refusal>;

fn done(message: impl Into<String>) -> Reply {
    Ok(Done { message: message.into(), job: None })
}

fn bad(field: &'static str, message: impl Into<String>) -> Refusal {
    Refusal { code: "bad_input", message: message.into(), field }
}

fn missing(field: &'static str, message: impl Into<String>) -> Refusal {
    Refusal { code: "not_found", message: message.into(), field }
}

// ------------------------------------------------------------------ 画面の値
fn is_output(name: &str) -> bool {
    name.starts_with(OUTPUT_PREFIX) && suffix_of(name).to_lowercase() == OUTPUT_SUFFIX
}

/// 出力フォルダの転記結果ファイル(新しい順)
fn outputs(st: &AppState) -> Vec<Value> {
    let Ok(dir) = std::fs::read_dir(settings::output_dir(st)) else { return vec![] };
    let mut files: Vec<(std::time::SystemTime, String, u64)> = dir
        .flatten()
        .filter_map(|e| {
            let name = e.file_name().to_string_lossy().into_owned();
            let meta = std::fs::metadata(e.path()).ok().filter(|m| m.is_file() && is_output(&name))?;
            Some((meta.modified().ok()?, name, meta.len()))
        })
        .collect();
    files.sort_by(|a, b| b.0.cmp(&a.0));
    files.truncate(OUTPUT_LIMIT);
    let time = |t| chrono::DateTime::<chrono::Local>::from(t).format("%Y/%m/%d %H:%M:%S").to_string();
    files.into_iter().map(|(t, name, size)| json!({"name": name, "size": size, "time": time(t)})).collect()
}

fn state(st: &AppState) -> Value {
    let running = jobs::running().filter(|j| j.kind == JOB_KIND);
    let choices: Vec<Value> = PITCH_CHOICES.iter().enumerate().map(|(i, label)| json!({"value": i + 1, "label": label})).collect();
    json!({
        "defaults": {"do_text": true, "do_photo": false, "do_shape": false, "pitch": settings::default_pitch(st)},
        "pitch_choices": choices,
        "source_dir": settings::source_dir(st),
        "output_dir": settings::output_dir(st).display().to_string(),
        "template": settings::template_path(st).display().to_string(),
        "outputs": outputs(st),
        "last": service::load_result(&st.conf),
        "running": running.as_ref().map(jobs::job_dict),
        "can_open": cfg!(windows),
        "form_note": "書式：Z512-R01へ1行毎に空けて手直し前提で転記されます。写真と図は元座標の位置で貼り付けます。",
    })
}

// ------------------------------------------------------------------ 転記実行
fn options(st: &AppState, body: &Map<String, Value>) -> Result<Options, Refusal> {
    let [do_text, do_photo, do_shape] = ["do_text", "do_photo", "do_shape"].map(|k| truthy(body.get(k)));
    if !(do_text || do_photo || do_shape) {
        return Err(bad("targets", "転記対象を1つ以上選択してください。"));
    }
    let pitch = match body.get("pitch") {
        None => settings::default_pitch(st),
        Some(v) => int_of(v).and_then(|n| i64::try_from(n).ok()).unwrap_or(0),
    };
    if !settings::pitch_in_range(pitch) {
        return Err(bad("pitch", "行間隔は「空けなし」〜「6行空け」から選んでください。"));
    }
    Ok(Options { do_text, do_photo, do_shape, pitch, ..Options::default() })
}

/// 旧書式ブック(この PC から見えるパス)を指定して転記を始める。
///
/// remember: 選んだブックのフォルダを「探し始めるフォルダ」として覚える。
/// 画面から送られたブック(作業フォルダに置いたもの)では覚えない。
fn start(st: &AppState, source: &str, body: &Map<String, Value>, remember: bool) -> Reply {
    let options = options(st, body)?;
    let text = strip(source);
    if text.is_empty() {
        return Err(bad("source", "旧書式ブックを選んでください。"));
    }
    let src = settings::resolve(text);
    if !src.is_file() {
        return Err(missing("source", format!("アクセス許可がないか、ファイルが存在しないため参照できません。\n{}", src.display())));
    }
    let name = name_of(&src);
    if !SOURCE_SUFFIXES.contains(&suffix_of(&name).to_lowercase().as_str()) {
        return Err(bad("source", "旧書式ブックは Excel ブック(.xls / .xlsx / .xlsm)を選んでください。"));
    }
    let template = settings::template_path(st);
    let problems = settings::template_problems(&template);
    if !problems.is_empty() {
        return Err(bad("template", format!("原紙シート[{SHEET_TPL}]のレイアウトが想定と異なります。設定で原紙を確かめてください。\n{}", problems.join("\n"))));
    }
    let out_dir = settings::output_dir(st);
    let why = logging::probe_writable(&out_dir);
    if !why.is_empty() {
        return Err(bad("output_dir", format!("出力フォルダに書き込めません: {}({why})", out_dir.display())));
    }
    if remember {
        st.settings.save(settings::KEY_SOURCE_DIR, json!(src.parent().unwrap_or(&src).display().to_string()));
    }
    let data = json!({"do_text": options.do_text, "do_photo": options.do_photo, "do_shape": options.do_shape, "pitch": options.pitch});
    let shown = src.display().to_string();
    let conf = st.conf.clone();
    let req = service::Request { source: src, template, out_dir, options };
    let job = jobs::start(JOB_KIND, &format!("書式変換: {name}"), Box::new(move |progress, cancel| service::convert(&conf, &req, progress, cancel)))
        .map_err(|running| Refusal { code: "busy", message: format!("{}を実行中です。終わってからもう一度押してください。", running.label), field: "" })?;
    trace::event("convert.start", &format!("転記を始めました: {shown}"), "INFO", Some(data), &[]);
    Ok(Done { message: format!("転記を始めました: {name}"), job: Some(jobs::job_dict(&job)) })
}

/// 走っている転記を中断する。Excel ブリッジは区切りで合図を見て、Excel を閉じてから止まる
fn cancel() -> Reply {
    let Some(job) = jobs::request_cancel(JOB_KIND) else {
        return Err(missing("", "中断できる転記はありません(もう終わったか、まだ始まっていません)。"));
    };
    trace::event("convert.cancel", &format!("中断を受け付けました: {}", job.label), "INFO", None, &[]);
    Ok(Done { message: "中断を受け付けました。Excel を閉じてから止まります。".into(), job: Some(jobs::job_dict(&job)) })
}

/// 1日より前に送られたブックを片付ける(作業フォルダにたまり続けないように)
fn sweep_uploads(root: &Path) {
    for e in std::fs::read_dir(root).into_iter().flatten().flatten() {
        let old = e.metadata().ok().filter(|m| m.is_dir()).and_then(|m| m.modified().ok()?.elapsed().ok()).is_some_and(|age| age > UPLOAD_KEEP);
        if old {
            let _ = std::fs::remove_dir_all(e.path());
        }
    }
}

/// 画面から送られた旧書式ブックを作業フォルダに置く(Excel が開けるように)
fn save_upload(st: &AppState, filename: &str, data: &[u8]) -> Result<PathBuf, Refusal> {
    let last = filename.rsplit(|c| c == '/' || (cfg!(windows) && c == '\\')).find(|p| !p.is_empty()).unwrap_or("");
    let name = if matches!(last, "" | "." | "..") { "旧書式.xls".into() } else { safe_name(last) };
    let root = st.conf.work_dir().join("uploads");
    sweep_uploads(&root);
    let folder = root.join(&uuid::Uuid::new_v4().simple().to_string()[..8]);
    let path = folder.join(name);
    std::fs::create_dir_all(&folder)
        .and_then(|_| std::fs::write(&path, data))
        .map_err(|e| bad("source", format!("送られたブックを置けませんでした: {}", logging::os_error_text(&e, &path))))?;
    Ok(path)
}

// ------------------------------------------------------------------ 出力
/// その PC の既定のアプリで開く(Windows は Excel・エクスプローラー・ブラウザ)
pub fn launch(p: &Path) -> Result<(), String> {
    #[cfg(windows)]
    {
        use std::os::windows::ffi::OsStrExt;
        let wide: Vec<u16> = p.as_os_str().encode_wide().chain(std::iter::once(0)).collect();
        let verb: Vec<u16> = "open\0".encode_utf16().collect();
        let got = unsafe { windows_sys::Win32::UI::Shell::ShellExecuteW(std::ptr::null_mut(), verb.as_ptr(), wide.as_ptr(), std::ptr::null(), std::ptr::null(), 1) } as isize;
        if got > 32 {
            return Ok(());
        }
        return Err(logging::os_error_text(&std::io::Error::from_raw_os_error(got as i32), p));
    }
    #[cfg(not(windows))]
    Err(format!("この PC では開けません: {}", p.display()))
}

fn open(p: &Path) -> Result<(), Refusal> {
    launch(&paths::py_resolve(p)).map_err(|e| bad("", format!("開けませんでした: {e}")))
}

fn windows_only(what: &str) -> Result<(), Refusal> {
    if cfg!(windows) { Ok(()) } else { Err(bad("", format!("{what}のは Windows でだけできます。"))) }
}

fn output_file(st: &AppState, name: &str) -> Option<PathBuf> {
    if name.contains(BAD_NAME) || !name.starts_with(OUTPUT_PREFIX) {
        return None;
    }
    Some(settings::output_dir(st).join(name)).filter(|p| p.is_file())
}

fn open_output(st: &AppState, name: &str) -> Reply {
    let Some(path) = output_file(st, name) else {
        return Err(missing("", format!("出力ファイルが見つかりません: {name}")));
    };
    windows_only("Excel で開く")?;
    open(&path)?;
    trace::event("convert.open", &format!("出力を開きました: {name}"), "INFO", None, &[]);
    done(format!("{name} を開きました。"))
}

fn open_folder(st: &AppState) -> Reply {
    windows_only("フォルダを開く")?;
    let folder = settings::output_dir(st);
    let _ = std::fs::create_dir_all(&folder);
    open(&folder)?;
    done("出力フォルダを開きました。")
}

/// 選んだ転記結果ファイルを消す(VBA DeleteTransferredSheets の Web 版、D7)
fn delete_outputs(st: &AppState, names: &[String]) -> Reply {
    let targets: Vec<PathBuf> = names.iter().filter_map(|n| output_file(st, n)).collect();
    if targets.is_empty() {
        return Err(missing("", "削除対象の転記済みファイルはありません。"));
    }
    let failed: Vec<String> = targets.iter().filter_map(|p| Some(format!("{}({})", name_of(p), logging::strerror(&std::fs::remove_file(p).err()?)))).collect();
    trace::event("convert.delete", &format!("転記済みファイルを {} 件削除しました", targets.len() - failed.len()), if failed.is_empty() { "INFO" } else { "WARN" },
                 Some(json!({"names": targets.iter().map(|p| name_of(p)).collect::<Vec<_>>(), "failed": failed})), &[]);
    if !failed.is_empty() {
        return Err(bad("", format!("削除できなかったファイルがあります(Excel で開いていないか確かめてください):\n{}", failed.join("\n"))));
    }
    done(format!("転記済みファイルを {} 件削除しました。", targets.len()))
}

/// OpenManual: 説明書 HTML を既定のブラウザで開く。無ければ VBA と同じ文言で知らせる
fn open_manual(st: &AppState) -> Reply {
    let path = settings::manual_path(st);
    if !Path::new(&path).is_file() {
        return Err(missing("", format!("説明書ファイルが見つかりません。\nパス: {path}\nネットワーク接続やファイルの配置場所を確認してください。")));
    }
    windows_only("説明書を開く")?;
    launch(Path::new(&path)).map_err(|e| bad("", format!("開けませんでした: {e}")))?;
    done("説明書を開きました。")
}

// ------------------------------------------------------------------ 画面と API
fn answer(st: &AppState, r: Reply) -> Response {
    match r {
        Err(e) => {
            let status = match e.code {
                "busy" => StatusCode::CONFLICT,
                "not_found" => StatusCode::NOT_FOUND,
                _ => StatusCode::BAD_REQUEST,
            };
            error_reply(status, e.code, &e.message, Some(e.field))
        }
        Ok(d) => {
            let mut out = state(st);
            out["message"] = json!(d.message);
            if let Some(job) = d.job {
                out["job"] = job;
            }
            jsonify(StatusCode::OK, &out)
        }
    }
}

pub async fn page(State(st): State<Shared>, headers: HeaderMap) -> Response {
    call(move || {
        let ctx = context! { state => minijinja::Value::from_serialize(state(&st)) };
        render(&st, "convert.html", context! { ..ctx, ..shell_context(&st, "convert", &headers, "") })
    })
    .await
}

pub async fn api_state(State(st): State<Shared>) -> Response {
    call(move || jsonify(StatusCode::OK, &state(&st))).await
}

pub async fn api_start(State(st): State<Shared>, headers: HeaderMap, body: Bytes) -> Response {
    call(move || {
        let b = body_json(&headers, &body);
        let source = b.get("source").map(str_of).unwrap_or_default();
        answer(&st, start(&st, &source, &b, true))
    })
    .await
}

/// 旧書式ブックをファイルとして受け取って転記を始める(参照で辿れない場所にあるとき)
pub async fn api_upload(State(st): State<Shared>, mut form: Multipart) -> Response {
    let mut file: Option<(String, Bytes)> = None;
    let mut fields = Map::new();
    while let Ok(Some(f)) = form.next_field().await {
        let name = f.name().unwrap_or("").to_string();
        let filename = f.file_name().map(String::from);
        let Ok(data) = f.bytes().await else { break };
        match filename {
            Some(n) if name == "file" && file.is_none() => file = Some((n, data)),
            Some(_) => {}
            None => {
                fields.entry(name).or_insert_with(|| json!(String::from_utf8_lossy(&data)));
            }
        }
    }
    call(move || {
        let Some((name, data)) = file.filter(|f| !f.0.is_empty()) else {
            return answer(&st, Err(bad("source", "旧書式ブックを選んでください。")));
        };
        let mut body: Map<String, Value> = ["do_text", "do_photo", "do_shape"].iter().map(|k| (k.to_string(), json!(fields.get(*k) == Some(&json!("1"))))).collect();
        body.insert("pitch".into(), fields.get("pitch").cloned().unwrap_or(json!("")));
        let started = save_upload(&st, &name, &data).and_then(|p| start(&st, &p.display().to_string(), &body, false));
        answer(&st, started)
    })
    .await
}

pub async fn api_cancel(State(st): State<Shared>) -> Response {
    call(move || answer(&st, cancel())).await
}

pub async fn api_open(State(st): State<Shared>, headers: HeaderMap, body: Bytes) -> Response {
    call(move || {
        let name = body_json(&headers, &body).get("name").map(str_of).unwrap_or_default();
        answer(&st, open_output(&st, &name))
    })
    .await
}

pub async fn api_open_folder(State(st): State<Shared>) -> Response {
    call(move || answer(&st, open_folder(&st))).await
}

pub async fn api_delete(State(st): State<Shared>, headers: HeaderMap, body: Bytes) -> Response {
    call(move || {
        let b = body_json(&headers, &body);
        let names: Vec<String> = b.get("names").and_then(Value::as_array).into_iter().flatten().map(str_or_empty).collect();
        answer(&st, delete_outputs(&st, &names))
    })
    .await
}

pub async fn api_manual(State(st): State<Shared>) -> Response {
    call(move || answer(&st, open_manual(&st))).await
}

/// サーバ側のフォルダを一覧する(「参照…」)。kind=book なら Excel ブックだけを出す
pub async fn api_fs_list(uri: Uri) -> Response {
    call(move || {
        let arg = |k: &str| crate::web::query_get(uri.query(), k);
        let html = arg("kind").as_deref() == Some("html");
        let suffixes: &[&str] = if html { &[".html", ".htm"] } else { &SOURCE_SUFFIXES };
        jsonify(StatusCode::OK, &crate::fs_browse::browse(&arg("path").unwrap_or_default(), suffixes))
    })
    .await
}

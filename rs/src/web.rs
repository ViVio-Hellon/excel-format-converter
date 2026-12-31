//! 画面と API の土台。ブラウザ版(Axum)もデスクトップ版(窓)も、同じ `router` を通る。
//!
//! 守り:
//! - Host 検証(127.0.0.1 / localhost だけ。DNS リバインディング対策)
//! - `/api/*` `/report/*` は起動トークン(`X-Tool-Token` / `?t=`)と同一オリジン確認。`/api/health` `/api/alive` は素通し
//! - ほかのサイト(`Sec-Fetch-Site: cross-site / same-site`)からの画面の読み込みは断る
//!
//! 画面: Jinja2 の書き方のテンプレートを minijinja で描く。CSS/JS は exe に埋め込み、URL に版を付ける。

use crate::app_config::AppConfig;
use crate::pyval::truthy;
use crate::user_settings::UserSettings;
use axum::body::Body;
use axum::extract::{Path as AxPath, Request, State};
use axum::http::{header, HeaderMap, HeaderValue, Method, StatusCode};
use axum::middleware::{self, Next};
use axum::response::{Html, IntoResponse, Response};
use axum::routing::{get, post};
use axum::Router;
use include_dir::{include_dir, Dir};
use minijinja::{context, Environment, Value as JValue};
use serde_json::json;
use std::sync::atomic::{AtomicBool, Ordering};
use std::sync::{Arc, Mutex};
use std::time::Instant;
use tokio::sync::Notify;

static STATIC_DIR: Dir<'_> = include_dir!("$CARGO_MANIFEST_DIR/../app/static");
static TEMPLATE_DIR: Dir<'_> = include_dir!("$CARGO_MANIFEST_DIR/../app/templates");
const BOOT_HTML: &str = include_str!("../assets/boot.html");

pub const TOKEN_REQUIRED_PREFIXES: [&str; 2] = ["/api/", "/report/"];
pub const TOKEN_EXEMPT_PATHS: [&str; 2] = ["/api/health", "/api/alive"];
pub const HEARTBEAT_MS: i64 = 20_000;
/// `/` を開いたときに入る画面(レールの先頭)
const HOME_URL: &str = "/convert";

pub const FOREIGN_PAGE_HTML: &str = "<!doctype html><meta charset=\"utf-8\">\n<title>作業標準書 書式変換</title>\n<body style=\"font-family:sans-serif;padding:2em;line-height:1.8\">\n<h1 style=\"font-size:1.2em\">この画面は、ほかのページから開かれたため表示しませんでした</h1>\n<p>いま使っている画面を守るためです(ほかのページがこのツールを読み込むと、\n使っている画面の操作ができなくなっていました)。</p>\n<p>ツールはデスクトップのショートカット(Start.vbs)か、ツールの画面から開いてください。</p>\n</body>";

pub struct AppState {
    pub conf: AppConfig,
    pub token: String,
    pub port: u16,
    pub started: Instant,
    pub ready: AtomicBool,
    pub stage: Mutex<(String, String)>,
    pub startup_error: Mutex<String>,
    pub settings: UserSettings,
    pub env: Environment<'static>,
    pub shutdown: Arc<Notify>,
}

pub type Shared = Arc<AppState>;

/// 起動トークン(Python `secrets.token_urlsafe(32)` と同じ長さ・同じ文字)。
pub fn new_token() -> String {
    use base64::Engine;
    let mut b = [0u8; 32];
    getrandom::getrandom(&mut b).expect("乱数");
    base64::engine::general_purpose::URL_SAFE_NO_PAD.encode(b)
}

/// API の応答の本文: 鍵の順・詰めた書き方・ASCII だけ(\uXXXX)・最後に改行(Flask `jsonify` と同じ形)。
fn json_text(v: &serde_json::Value) -> String {
    fn sorted(v: &serde_json::Value) -> serde_json::Value {
        match v {
            serde_json::Value::Object(m) => {
                let mut keys: Vec<&String> = m.keys().collect();
                keys.sort();
                serde_json::Value::Object(keys.into_iter().map(|k| (k.clone(), sorted(&m[k]))).collect())
            }
            serde_json::Value::Array(a) => a.iter().map(sorted).collect(),
            other => other.clone(),
        }
    }
    ascii(&sorted(v).to_string(), "") + "\n"
}

/// ASCII の外と、`also` にある字を \uXXXX に。
fn ascii(text: &str, also: &str) -> String {
    let mut out = String::with_capacity(text.len());
    for ch in text.chars() {
        if ch.is_ascii() && !also.contains(ch) {
            out.push(ch);
        } else {
            for u in ch.encode_utf16(&mut [0u16; 2]) {
                out.push_str(&format!("\\u{u:04x}"));
            }
        }
    }
    out
}

pub fn jsonify(status: StatusCode, v: &serde_json::Value) -> Response {
    (status, [(header::CONTENT_TYPE, "application/json")], json_text(v)).into_response()
}

/// 断り・エラーの応答。`field` は画面のどの項目か(None = 項目を付けない)
pub fn error_reply(status: StatusCode, code: &str, message: &str, field: Option<&str>) -> Response {
    let mut v = json!({"error": {"code": code, "message": message}});
    if let Some(f) = field {
        v["error"]["field"] = json!(f);
    }
    jsonify(status, &v)
}

/// 重い処理(ファイル・フォルダを見るもの)を別のスレッドで。落ちたら記録番号つきの 500
pub async fn call(f: impl FnOnce() -> Response + Send + 'static) -> Response {
    crate::trace::blocking(f).await.unwrap_or_else(|e| server_error("RuntimeError", &e.to_string()))
}

fn templates(version: String) -> Environment<'static> {
    let mut env = Environment::new();
    // 文字の逃がし方は Jinja2(MarkupSafe)と同じにする: & < > " ' だけ(minijinja の既定は / まで逃がす)
    env.set_formatter(|out, state, value| {
        if state.auto_escape() == minijinja::AutoEscape::None || value.is_safe() {
            return minijinja::escape_formatter(out, state, value);
        }
        if value.is_none() || value.is_undefined() {
            return Ok(());
        }
        let text = value.to_string();
        let mut esc = String::with_capacity(text.len());
        for ch in text.chars() {
            match ch {
                '&' => esc.push_str("&amp;"),
                '<' => esc.push_str("&lt;"),
                '>' => esc.push_str("&gt;"),
                '"' => esc.push_str("&#34;"),
                '\'' => esc.push_str("&#39;"),
                c => esc.push(c),
            }
        }
        out.write_str(&esc).map_err(|_| minijinja::Error::new(minijinja::ErrorKind::WriteFailure, "書けません"))
    });
    // 改行は LF に揃える(Jinja2 の newline_sequence と同じ。Windows で取り出したテンプレートは CRLF になる)
    env.set_loader(|name| Ok(TEMPLATE_DIR.get_file(name).and_then(|f| f.contents_utf8()).map(|t| t.replace("\r\n", "\n"))));
    // Flask の url_for('static', filename=...) と同じ URL(版を付ける)
    env.add_function("url_for", move |endpoint: String, kwargs: minijinja::value::Kwargs| -> Result<String, minijinja::Error> {
        let filename: String = kwargs.get("filename")?;
        kwargs.assert_all_used()?;
        if endpoint != "static" {
            return Err(minijinja::Error::new(minijinja::ErrorKind::InvalidOperation, format!("未対応の url_for: {endpoint}")));
        }
        Ok(format!("/static/{filename}?v={version}"))
    });
    // Flask の tojson と同じ(鍵の順・ASCII だけ・< > & ' は \u で逃がす)
    env.add_filter("tojson", |v: minijinja::Value| -> Result<minijinja::Value, minijinja::Error> {
        let j: serde_json::Value = serde_json::to_value(&v).map_err(|e| minijinja::Error::new(minijinja::ErrorKind::InvalidOperation, e.to_string()))?;
        Ok(minijinja::Value::from_safe_string(flask_tojson(&j)))
    });
    // Python の dict.get と、設定画面の section.label()
    env.set_unknown_method_callback(|_state, value, method, args| {
        use minijinja::value::ValueKind;
        if value.kind() == ValueKind::Map {
            match (method, args) {
                ("get", [key]) => return Ok(value.get_item(key).ok().filter(|v| !v.is_undefined()).unwrap_or(minijinja::Value::from(()))),
                ("get", [key, default]) => return Ok(value.get_item(key).ok().filter(|v| !v.is_undefined()).unwrap_or(default.clone())),
                ("label", []) => return value.get_attr("label"),
                ("items", []) => {
                    let mut out = Vec::new();
                    for k in value.try_iter()? {
                        let v = value.get_item(&k)?;
                        out.push(minijinja::Value::from(vec![k, v]));
                    }
                    return Ok(minijinja::Value::from(out));
                }
                _ => {}
            }
        }
        Err(minijinja::Error::from(minijinja::ErrorKind::UnknownMethod))
    });
    env
}

/// Flask `tojson`: `json.dumps(sort_keys=True, ensure_ascii=True)` に < > & ' の逃がしを足したもの。
pub fn flask_tojson(v: &serde_json::Value) -> String {
    ascii(&crate::trace::py_json_sorted(v), "<>&'")
}

pub fn build_state(conf: AppConfig, token: String, port: u16, settings: UserSettings, shutdown: Arc<Notify>) -> Shared {
    let env = templates(conf.version());
    Arc::new(AppState {
        conf,
        token,
        port,
        started: Instant::now(),
        ready: AtomicBool::new(false),
        stage: Mutex::new(("アプリを準備中".into(), "prepare".into())),
        startup_error: Mutex::new(String::new()),
        settings,
        env,
        shutdown,
    })
}

pub fn router(state: Shared) -> Router {
    Router::new()
        .route("/", get(root))
        .route("/favicon.ico", get(|| async { StatusCode::NO_CONTENT }))
        .route("/static/{*path}", get(static_file))
        .route("/api/health", get(health))
        .route("/api/alive", post(alive))
        .route("/api/shutdown", post(shutdown))
        .route("/api/jobs", get(|| async { jsonify(StatusCode::OK, &crate::jobs::jobs_dict()) }))
        .route("/convert", get(crate::convert::page))
        .route("/api/convert/state", get(crate::convert::api_state))
        .route("/api/convert/start", post(crate::convert::api_start))
        .route("/api/convert/upload", post(crate::convert::api_upload))
        .route("/api/convert/cancel", post(crate::convert::api_cancel))
        .route("/api/convert/open", post(crate::convert::api_open))
        .route("/api/convert/open-folder", post(crate::convert::api_open_folder))
        .route("/api/convert/delete", post(crate::convert::api_delete))
        .route("/api/convert/manual", post(crate::convert::api_manual))
        .route("/api/fs/list", get(crate::convert::api_fs_list))
        .route("/settings", get(crate::settings::page))
        .route("/api/settings/state", get(crate::settings::api_state))
        .route("/api/settings/save", post(crate::settings::api_save))
        .route("/api/log/client", post(crate::log_view::api_client))
        .route("/api/log/events", get(crate::log_view::api_events))
        .route("/api/log/chain", get(crate::log_view::api_chain))
        .route("/api/log/open", post(crate::log_view::api_open))
        .fallback(not_found)
        .layer(axum::extract::DefaultBodyLimit::disable())
        .layer(middleware::from_fn(write_lock))
        .layer(middleware::from_fn_with_state(state.clone(), security))
        .layer(middleware::from_fn(record))
        .with_state(state)
}

// ------------------------------------------------------------------
// 記録(要求ごとに記録番号。書く操作・断り・エラーを残す)と、応答の頭書き
// ------------------------------------------------------------------
pub const QUIET_PATHS: [&str; 5] = ["/api/health", "/api/alive", "/api/jobs", "/favicon.ico", "/api/log/client"];
pub const RID_HEADER: &str = "X-Request-Id";
pub const SCREEN_HEADER: &str = "X-Screen-Id";
pub const STATIC_MAX_AGE: u64 = 7 * 24 * 60 * 60;
/// 受け取る本文の上限(送られた旧書式ブックを含む)
const MAX_BODY: usize = 1024 * 1024 * 1024;

/// 応答に付ける印: 思わぬエラーを記録済み(Python g.recorded)。
#[derive(Clone)]
pub struct Recorded;

fn is_json_type(ct: &str) -> bool {
    let mime = ct.split(';').next().unwrap_or("").trim().to_ascii_lowercase();
    mime == "application/json" || (mime.starts_with("application/") && mime.ends_with("+json"))
}

async fn record(req: Request, next: Next) -> Response {
    let t0 = Instant::now();
    let rid = uuid::Uuid::new_v4().simple().to_string()[..8].to_string();
    let (parts, body) = req.into_parts();
    let bytes = axum::body::to_bytes(body, MAX_BODY).await.unwrap_or_default();
    let ct = parts.headers.get(header::CONTENT_TYPE).and_then(|v| v.to_str().ok()).unwrap_or("").to_string();
    let sent = if is_json_type(&ct) { serde_json::from_slice::<serde_json::Value>(&bytes).unwrap_or(serde_json::Value::Null) } else { serde_json::Value::Null };
    let path = percent_decode(parts.uri.path());
    let query = parts.uri.query().unwrap_or("").to_string();
    let method = parts.method.clone();
    let ctx = crate::trace::ReqCtx {
        rid: rid.clone(),
        sid: parts.headers.get(SCREEN_HEADER).and_then(|v| v.to_str().ok()).unwrap_or("").to_string(),
        path: if query.is_empty() { path.clone() } else { crate::trace::clean_path(&format!("{path}?{query}")) },
        method: method.to_string(),
        sent: sent.clone(),
        t0: Some(t0),
    };
    let static_v = path.starts_with("/static/") && query_get(Some(&query), "v").is_some_and(|v| !v.is_empty());
    let req = Request::from_parts(parts, Body::from(bytes));
    let keep = ctx.clone();
    let res = crate::trace::TASK_CTX.scope(ctx, async move { next.run(req).await }).await;
    let (mut parts, body) = res.into_parts();
    let h = &mut parts.headers;
    h.insert(RID_HEADER, HeaderValue::from_str(&rid).unwrap());
    h.insert("X-Content-Type-Options", HeaderValue::from_static("nosniff"));
    h.insert("X-Frame-Options", HeaderValue::from_static("SAMEORIGIN"));
    h.insert("Referrer-Policy", HeaderValue::from_static("no-referrer"));
    if path.starts_with("/static/") {
        let v = if static_v { format!("public, max-age={STATIC_MAX_AGE}, immutable") } else { "no-cache".into() };
        h.insert(header::CACHE_CONTROL, HeaderValue::from_str(&v).unwrap());
    } else {
        h.insert(header::CACHE_CONTROL, HeaderValue::from_static("no-store"));
        h.insert(header::PRAGMA, HeaderValue::from_static("no-cache"));
        h.insert(header::EXPIRES, HeaderValue::from_static("0"));
    }
    let recorded = parts.extensions.get::<Recorded>().is_some();
    if path.starts_with("/static/") || QUIET_PATHS.contains(&path.as_str()) || recorded {
        return Response::from_parts(parts, body);
    }
    let status = parts.status.as_u16();
    let is_api = path.starts_with("/api/");
    let rct = parts.headers.get(header::CONTENT_TYPE).and_then(|v| v.to_str().ok()).unwrap_or("").to_string();
    let mime = rct.split(';').next().unwrap_or("").trim().to_ascii_lowercase();
    if method == Method::GET && status < 400 {
        if !is_api && mime == "text/html" {
            crate::trace::TASK_CTX.scope(keep, async { crate::trace::event("screen", "", "INFO", None, &[("st", json!(status))]) }).await;
        }
        return Response::from_parts(parts, body);
    }
    let ms = (t0.elapsed().as_secs_f64() * 1000.0).round() as i64;
    let (body, err) = if is_json_type(&rct) {
        let b = axum::body::to_bytes(body, MAX_BODY).await.unwrap_or_default();
        let v: serde_json::Value = serde_json::from_slice(&b).unwrap_or(serde_json::Value::Null);
        let mut err = v.get("error").cloned().filter(|e| !e.is_null() && e != &json!({}) && e != &json!("")).unwrap_or(json!({}));
        if (err == json!({})) && v.is_object() && v.get("ok") == Some(&json!(false)) {
            err = json!({"code": v.get("reason").cloned().unwrap_or(json!("")), "message": v.get("message").cloned().unwrap_or(json!(""))});
        }
        (Body::from(b), err)
    } else {
        (body, json!({}))
    };
    let (msg, code) = match &err {
        serde_json::Value::Object(m) => (m.get("message").map(crate::pyval::str_or_empty).unwrap_or_default(), m.get("code").cloned().unwrap_or(json!(""))),
        _ => (String::new(), json!("")),
    };
    let has_err = match &err {
        serde_json::Value::Object(m) => !m.is_empty(),
        serde_json::Value::Null => false,
        serde_json::Value::String(s) => !s.is_empty(),
        _ => true,
    };
    let level = if status >= 500 { "ERROR" } else if status >= 400 || has_err { "WARN" } else { "INFO" };
    crate::trace::TASK_CTX
        .scope(keep, async { crate::trace::event("request", &msg, level, Some(json!({"sent": sent, "reason": code})), &[("st", json!(status)), ("ms", json!(ms))]) })
        .await;
    Response::from_parts(parts, body)
}

fn percent_decode(s: &str) -> String {
    let b = s.as_bytes();
    let mut out = Vec::with_capacity(b.len());
    let mut i = 0;
    while i < b.len() {
        let hex = (b[i] == b'%').then(|| b.get(i + 1..i + 3)).flatten().and_then(|h| u8::from_str_radix(std::str::from_utf8(h).ok()?, 16).ok());
        out.push(hex.unwrap_or(b[i]));
        i += if hex.is_some() { 3 } else { 1 };
    }
    String::from_utf8_lossy(&out).into_owned()
}

/// 書く要求は 1 つずつ通す(Python `_WRITE_LOCK`)。心拍と長時間処理の様子見は待たせない。
static WRITE_LOCK: tokio::sync::Mutex<()> = tokio::sync::Mutex::const_new(());
pub const NO_LOCK_PREFIXES: [&str; 2] = ["/api/jobs", "/api/alive"];

async fn write_lock(req: Request, next: Next) -> Response {
    // 要求が来ている = 誰かが見ている(Python `_note_someone_is_here`)。心拍の口は除く
    if req.uri().path() != "/api/alive" {
        if let Some(w) = crate::idle::get() {
            w.beat(req.headers().get(SCREEN_HEADER).and_then(|v| v.to_str().ok()).unwrap_or(""), None, false);
        }
    }
    let write = !matches!(*req.method(), Method::GET | Method::HEAD | Method::OPTIONS) && !NO_LOCK_PREFIXES.iter().any(|p| req.uri().path().starts_with(p));
    if write {
        let _g = WRITE_LOCK.lock().await;
        return next.run(req).await;
    }
    next.run(req).await
}

/// 思わぬエラー。記録番号を画面に出し、記録に 1 行(error.server)残す。
pub fn server_error(kind: &str, what: &str) -> Response {
    let ctx = crate::trace::current_ctx().unwrap_or_default();
    let path = ctx.path.split('?').next().unwrap_or("").to_string();
    crate::logging::error("app", &format!("思わぬエラー rid={} {} {path}\n{kind}: {what}", ctx.rid, ctx.method));
    let mut extra = vec![("st", json!(500))];
    if let Some(t) = ctx.t0 {
        extra.push(("ms", json!((t.elapsed().as_secs_f64() * 1000.0).round() as i64)));
    }
    crate::trace::event_exc("error.server", what, "ERROR", Some(json!({"sent": ctx.sent})), &extra, kind);
    let message = format!("思わぬエラーが起きました。記録番号 {} を管理者に伝えてください(設定 →「記録」で中身を見られます)。", ctx.rid);
    let mut res = if path.starts_with("/api/") {
        jsonify(StatusCode::INTERNAL_SERVER_ERROR, &json!({"error": {"code": "server_error", "message": message}, "rid": ctx.rid}))
    } else {
        let page = format!("<!doctype html><meta charset='utf-8'><title>エラー</title><p style='font:16px sans-serif;margin:2em'>{message}</p>");
        (StatusCode::INTERNAL_SERVER_ERROR, Html(page)).into_response()
    };
    res.extensions_mut().insert(Recorded);
    res
}

// ------------------------------------------------------------------
// 守り
// ------------------------------------------------------------------
/// 問いの値(無ければ None。`+` は空白)。
pub fn query_get(q: Option<&str>, key: &str) -> Option<String> {
    let decode = |s: &str| percent_decode(&s.replace('+', " "));
    q.unwrap_or("").split('&').filter(|p| !p.is_empty()).map(|p| p.split_once('=').unwrap_or((p, ""))).find(|(k, _)| decode(k) == key).map(|(_, v)| decode(v))
}

/// 時間で中身が漏れない比べ方(Python `secrets.compare_digest`)。
fn same_bytes(a: &[u8], b: &[u8]) -> bool {
    if a.len() != b.len() {
        return false;
    }
    a.iter().zip(b).fold(0u8, |acc, (x, y)| acc | (x ^ y)) == 0
}

/// デスクトップ版の窓から来た要求の印(`desktop::Core::handle` だけが付ける。TCP からは付かない)
#[derive(Clone, Copy, Debug)]
pub struct Bridged;

/// デスクトップ版の窓の宛先(Python `BRIDGE_HOSTS` と同じ)。Windows(WebView2)は http://app.localhost、ほかは app://localhost
pub const BRIDGE_HOSTS: [&str; 2] = ["app.localhost", "localhost"];

async fn security(State(st): State<Shared>, req: Request, next: Next) -> Response {
    let headers = req.headers().clone();
    let path = req.uri().path().to_string();
    let bridged = req.extensions().get::<Bridged>().is_some();
    let host = headers
        .get(header::HOST)
        .and_then(|v| v.to_str().ok())
        .map(str::to_string)
        .or_else(|| if bridged { req.uri().host().map(str::to_string) } else { None })
        .unwrap_or_default()
        .split(':')
        .next()
        .unwrap_or("")
        .to_string();
    // 窓からの要求は TCP を通らないのでリバインディングの心配は無いが、知らない宛先は断る
    let host_ok = host == "127.0.0.1" || host == "localhost" || (bridged && (BRIDGE_HOSTS.contains(&host.as_str()) || host.is_empty()));
    if !host_ok {
        crate::logging::warn("app", &format!("Host不一致で拒否: {host}"));
        return error_reply(StatusCode::BAD_REQUEST, "bad_host", "このアドレスからは利用できません", None);
    }
    let site = headers.get("Sec-Fetch-Site").and_then(|v| v.to_str().ok()).unwrap_or("").to_string();
    if !TOKEN_REQUIRED_PREFIXES.iter().any(|p| path.starts_with(p)) {
        if req.method() == Method::GET && !path.starts_with("/static/") && (site == "cross-site" || site == "same-site") {
            crate::logging::warn("app", &format!("ほかのページからの画面の読み込みを断りました: {path} ({site})"));
            return (StatusCode::FORBIDDEN, [(header::CONTENT_TYPE, "text/html; charset=utf-8")], FOREIGN_PAGE_HTML).into_response();
        }
        return next.run(req).await;
    }
    if !site.is_empty() && site != "same-origin" && site != "none" {
        crate::logging::warn("app", &format!("別オリジンからの要求を拒否: {site} {path}"));
        return error_reply(StatusCode::FORBIDDEN, "cross_origin", "別のページからは利用できません", None);
    }
    if TOKEN_EXEMPT_PATHS.contains(&path.as_str()) {
        return next.run(req).await;
    }
    let supplied = headers
        .get("X-Tool-Token")
        .and_then(|v| v.to_str().ok())
        .map(str::to_string)
        .filter(|s| !s.is_empty())
        .unwrap_or_else(|| query_get(req.uri().query(), "t").unwrap_or_default());
    if !same_bytes(supplied.as_bytes(), st.token.as_bytes()) {
        crate::logging::warn("app", &format!("トークン不一致で拒否: {path}"));
        return error_reply(StatusCode::UNAUTHORIZED, "bad_token", "この画面は無効になりました。アプリを開き直してください", None);
    }
    next.run(req).await
}

// ------------------------------------------------------------------
// 画面
// ------------------------------------------------------------------
fn favicon_svg() -> String {
    // Python `shell.favicon` と同じ(modes.MAIN の色と印)
    "<svg xmlns=\"http://www.w3.org/2000/svg\" viewBox=\"0 0 32 32\"><rect width=\"32\" height=\"32\" rx=\"6\" fill=\"#0e6b84\"/><text x=\"16\" y=\"21\" font-size=\"13\" font-family=\"sans-serif\" font-weight=\"bold\" text-anchor=\"middle\" fill=\"#ffffff\">DB</text></svg>".to_string()
}

/// 帯に常時出す値: 原紙と出力フォルダ(どこから作ってどこへ出すか)
fn ribbon(st: &AppState) -> JValue {
    let set = |key: &str| Some(st.settings.get_str(key)).filter(|t| !t.is_empty());
    context! {
        template => set(crate::settings::KEY_TEMPLATE).unwrap_or_else(|| "同梱の原紙(Z512-R01)".into()),
        output => set(crate::settings::KEY_OUTPUT_DIR).unwrap_or_else(|| crate::settings::default_output_dir(&st.conf).display().to_string()),
    }
}

/// `base.html` が必要とする値一式。`settings_badge` は「設定」に付ける印(空なら付けない)
pub fn shell_context(st: &AppState, active: &str, headers: &HeaderMap, settings_badge: &str) -> JValue {
    let nav = vec![
        context! { key => "convert", label => "書式変換", url => "/convert", note => "旧書式の作業標準書を新書式に転記する", badge => "", badge_kind => "todo", ready => true },
        context! { key => "settings", label => "設定", url => "/settings", note => "原紙・出力フォルダ・記録・この端末", badge => settings_badge, badge_kind => "todo", ready => true },
    ];
    let screen_id = headers.get(SCREEN_HEADER).and_then(|v| v.to_str().ok()).filter(|s| !s.is_empty()).map(str::to_string).unwrap_or_else(|| uuid::Uuid::new_v4().simple().to_string());
    context! {
        active => active,
        nav => nav,
        mode => "main",
        display_name => st.conf.display_name(),
        version_label => st.conf.version_label(),
        favicon => favicon_svg(),
        token => st.token.clone(),
        // このタブの番号。自動終了の見張りが画面ごとに数えるためのもの
        screen_id => screen_id,
        ribbon => ribbon(st),
        health_poll_ms => st.conf.health_poll_seconds() * 1000,
        log_poll_ms => (st.conf.job_poll_ms() * 3).max(500),
        alive_poll_ms => HEARTBEAT_MS,
    }
}

pub fn render(st: &AppState, name: &str, ctx: JValue) -> Response {
    match st.env.get_template(name).and_then(|t| t.render(ctx)) {
        Ok(html) => Html(html).into_response(),
        Err(e) => {
            server_error("TemplateError", &format!("画面を描けませんでした: {name}: {e:#}"))
        }
    }
}

/// 待機画面(Python `boot_screen.render` と同じ HTML)。
pub fn boot_html(conf: &AppConfig, token: &str, home_url: &str) -> String {
    let esc = |s: &str| s.replace('&', "&amp;").replace('<', "&lt;").replace('>', "&gt;").replace('"', "&quot;");
    let js = |s: &str| {
        let j = serde_json::to_string(s).unwrap();
        j[1..j.len() - 1].to_string()
    };
    BOOT_HTML
        .replace("@@DISPLAY_NAME@@", &esc(&conf.display_name()))
        .replace("@@VERSION_LABEL@@", &esc(&conf.version_label()))
        .replace("@@POLL_MS@@", &conf.job_poll_ms().to_string())
        .replace("@@APP_ID@@", &js(&conf.app_id()))
        .replace("@@TOKEN@@", &js(token))
        .replace("@@HOME_URL@@", &js(home_url))
}

/// 準備が終わるまでは起動待機画面を出す。終わっていれば業務画面へ
async fn root(State(st): State<Shared>) -> Response {
    if !st.ready.load(Ordering::SeqCst) {
        return Html(boot_html(&st.conf, &st.token, HOME_URL)).into_response();
    }
    (StatusCode::FOUND, [(header::LOCATION, HOME_URL), (header::CONTENT_TYPE, "text/html; charset=utf-8")]).into_response()
}

fn content_type(path: &str) -> &'static str {
    match path.rsplit('.').next().unwrap_or("") {
        "css" => "text/css; charset=utf-8",
        "js" | "mjs" => "text/javascript; charset=utf-8",
        "svg" => "image/svg+xml",
        "png" => "image/png",
        "ico" => "image/vnd.microsoft.icon",
        "woff2" => "font/woff2",
        "json" => "application/json",
        "html" => "text/html; charset=utf-8",
        _ => "application/octet-stream",
    }
}

/// 静的ファイル(Flask の send_static_file と同じく ETag を付け、同じなら 304)。
async fn static_file(AxPath(path): AxPath<String>, headers: HeaderMap) -> Response {
    if path.contains("..") {
        return not_found_response("/static/");
    }
    match STATIC_DIR.get_file(&path) {
        Some(f) => {
            let data = f.contents();
            // 中身から作る印(FNV-1a)。exe に埋め込んだので、入れ替えれば変わる
            let mut h: u64 = 0xcbf29ce484222325;
            for &b in data {
                h ^= b as u64;
                h = h.wrapping_mul(0x100000001b3);
            }
            let etag = format!("\"{}-{:016x}\"", data.len(), h);
            let hit = headers.get(header::IF_NONE_MATCH).and_then(|v| v.to_str().ok()).map_or(false, |v| v.split(',').any(|t| t.trim() == etag || t.trim() == "*"));
            let mut res = if hit { (StatusCode::NOT_MODIFIED, ()).into_response() } else { Response::new(Body::from(data)) };
            if !hit {
                res.headers_mut().insert(header::CONTENT_TYPE, HeaderValue::from_static(content_type(&path)));
            }
            res.headers_mut().insert(header::ETAG, HeaderValue::from_str(&etag).unwrap());
            res
        }
        None => not_found_response("/static/"),
    }
}

fn not_found_response(path: &str) -> Response {
    let msg = if path.starts_with("/api/") { "その操作はありません" } else { "ページが見つかりません" };
    error_reply(StatusCode::NOT_FOUND, "not_found", msg, None)
}

async fn not_found(req: Request) -> Response {
    not_found_response(req.uri().path())
}

// ------------------------------------------------------------------
// API
// ------------------------------------------------------------------
async fn health(State(st): State<Shared>) -> Response {
    let (stage, stage_key) = st.stage.lock().unwrap().clone();
    let uptime = (st.started.elapsed().as_secs_f64() * 10.0).round() / 10.0;
    jsonify(StatusCode::OK, &json!({
        "app_id": st.conf.app_id(),
        "display_name": st.conf.display_name(),
        "version": st.conf.version(),
        "app_root": crate::app_config::app_root().display().to_string(),
        "mode": "main",
        "port": st.port,
        "pid": std::process::id(),
        "ready": st.ready.load(Ordering::SeqCst),
        "stage": stage,
        "stage_key": stage_key,
        "startup_error": st.startup_error.lock().unwrap().clone(),
        "uptime_sec": uptime,
        "job": crate::jobs::running_note(),
    }))
}

/// 本文の JSON(辞書でなければ空)
pub fn body_json(headers: &HeaderMap, body: &[u8]) -> serde_json::Map<String, serde_json::Value> {
    let ct = headers.get(header::CONTENT_TYPE).and_then(|v| v.to_str().ok()).unwrap_or("");
    if !is_json_type(ct) {
        return Default::default();
    }
    match serde_json::from_slice(body) {
        Ok(serde_json::Value::Object(m)) => m,
        _ => Default::default(),
    }
}

/// 心拍(Python `alive`)。leaving=閉じた / resumed=戻った / visible=false 裏に回った。画面の番号は本文の screen_id。
async fn alive(headers: HeaderMap, body: axum::body::Bytes) -> Response {
    let b = body_json(&headers, &body);
    let screen = if truthy(b.get("screen_id")) { crate::pyval::str_of(&b["screen_id"]) } else { String::new() };
    // 連携契約 v1: 画面ごとの「保存していない変更」・表か裏か・閉じた(--stop・× の確かめで使う)
    {
        let dirty = match b.get("dirty") {
            Some(serde_json::Value::Bool(d)) => Some(*d),
            _ => None,
        };
        let visible = match b.get("visible") {
            Some(serde_json::Value::Bool(v)) => Some(*v),
            _ => None,
        };
        crate::control::client_report(&screen, dirty, visible, truthy(b.get("leaving")));
    }
    let Some(watch) = crate::idle::get() else { return jsonify(StatusCode::OK, &json!({"ok": true, "watching": false})) };
    if truthy(b.get("leaving")) {
        watch.leaving(&screen);
    } else if truthy(b.get("resumed")) {
        let gap = b.get("gap_ms").and_then(|v| match v {
            serde_json::Value::Number(n) => n.as_f64(),
            serde_json::Value::String(s) => crate::pyval::parse_float(s),
            serde_json::Value::Bool(x) => Some(*x as i32 as f64),
            _ => None,
        }).filter(|f| !f.is_nan()).unwrap_or(0.0).max(0.0);
        watch.resumed(&screen, gap / 1000.0, b.get("visible") != Some(&serde_json::Value::Bool(false)));
    } else if b.get("visible") == Some(&serde_json::Value::Bool(false)) {
        watch.hidden(&screen);
    } else {
        watch.beat(&screen, if truthy(b.get("visible")) { Some(true) } else { None }, false);
    }
    jsonify(StatusCode::OK, &json!({"ok": true, "watching": true}))
}

/// 安全な停止(Python `shutdown`)。
async fn shutdown(State(st): State<Shared>, headers: HeaderMap, body: axum::body::Bytes) -> Response {
    let force = truthy(body_json(&headers, &body).get("force"));
    // 実行中の長時間処理があるときは、止めずに理由を返す(転記の途中で落とすと Excel が残る)
    let running = crate::jobs::busy_labels();
    if !running.is_empty() && !force {
        return jsonify(StatusCode::CONFLICT, &json!({"stopped": false, "reason": "busy", "running": running,
            "message": "実行中の処理があります。中断して終了しますか?"}));
    }
    // 保存していない変更のある画面(連携契約 v1。Python 版には無い)
    if crate::control::unsaved() && !force {
        return jsonify(StatusCode::CONFLICT, &json!({"stopped": false, "reason": "unsaved", "running": [],
            "message": "保存していない変更があります。捨てて終了しますか?"}));
    }
    crate::logging::info("app.routes.health", &format!("停止要求を受け付けました (force={})", if force { "True" } else { "False" }));
    let busy = !running.is_empty();
    crate::trace::event("app.stop", &format!("終了の操作で終了します{}", if busy { "(実行中の処理を中断)" } else { "" }), if busy { "WARN" } else { "INFO" },
        Some(json!({"force": force, "running": running})), &[]);
    let n = st.shutdown.clone();
    tokio::spawn(async move {
        tokio::time::sleep(std::time::Duration::from_millis(400)).await;
        n.notify_waiters();
        n.notify_one();
    });
    jsonify(StatusCode::OK, &json!({"stopped": true, "message": "終了します"}))
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn boot_screen_has_no_leftover_marks() {
        let d = tempfile::tempdir().unwrap();
        let conf = AppConfig::load_from(&d.path().join("none.json"));
        let html = boot_html(&conf, "tok-EN_123", "/convert");
        assert!(!html.contains("@@"), "差し込み漏れ");
        assert!(html.contains("token: \"tok-EN_123\""));
        assert!(html.contains("<title>作業標準書 書式変換 — 起動中</title>"));
        assert!(html.contains("href=\"/convert\""));
    }

    #[test]
    fn token_is_like_python_token_urlsafe_32() {
        let t = new_token();
        assert_eq!(t.len(), 43);
        assert!(t.chars().all(|c| c.is_ascii_alphanumeric() || c == '-' || c == '_'));
        assert_ne!(t, new_token());
    }

    #[test]
    fn escape_like_markupsafe() {
        let d = tempfile::tempdir().unwrap();
        let conf = AppConfig::load_from(&d.path().join("none.json"));
        let mut env = templates(conf.version());
        env.add_template("t.html", "{{ v }}").unwrap();
        assert!(!TEMPLATE_DIR.get_file("convert.html").unwrap().contents_utf8().unwrap().is_empty());
        let out = env.get_template("t.html").unwrap().render(context! { v => "a/b<c>&\"d'" }).unwrap();
        assert_eq!(out, "a/b&lt;c&gt;&amp;&#34;d&#39;");
    }
}

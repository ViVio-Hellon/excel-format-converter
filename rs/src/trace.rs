//! 操作の記録(書く側と読む側)。1 行 = 1 つの出来事(JSON)。
//! ファイル: `<記録の置き場所>\formatconverter_記録_<PC名>_YYYYMMDD.jsonl`。書けなくても業務は止めない。
//! JSON は Python の `json.dumps(ensure_ascii=False)` と同じ書き方(", " と ": "・小数の書き方)。

use crate::logging;
use regex::Regex;
use serde_json::{json, Map, Value};
use std::cell::RefCell;
use std::path::PathBuf;
use std::sync::{LazyLock, Mutex, OnceLock};

pub const PREFIX: &str = "formatconverter_記録_";
/// 0.2.1(このツールだけのファイル)
pub const LEGACY_PREFIX: &str = "ExcelFormatConverter_記録_";
/// 0.2.0 まで(db-viewer と同じ名前。このツールの版が書いた行だけを読み、消さない)
pub const SHARED_LEGACY_PREFIX: &str = "記録_";
const LEGACY_TOOL_DIR: &str = "ExcelFormatConverter";
const LEGACY_SHARED_VERSIONS: [&str; 6] = ["0.1.0", "0.1.1", "0.1.2", "0.1.3", "0.1.4", "0.2.0"];
pub const SUFFIX: &str = ".jsonl";
const MAX_TEXT: usize = 400;
const MAX_ITEMS: usize = 20;

static LOCK: Mutex<()> = Mutex::new(());
static VERSION: OnceLock<String> = OnceLock::new();

/// 要求の中で分かること(Flask の g / request)。
#[derive(Debug, Clone, Default)]
pub struct ReqCtx {
    pub rid: String,
    pub sid: String,
    pub path: String,
    pub method: String,
    pub sent: Value,
    /// 要求を受けた時刻(思わぬエラーの「かかった時間」)
    pub t0: Option<std::time::Instant>,
}

tokio::task_local! {
    pub static TASK_CTX: ReqCtx;
}
thread_local! {
    static THREAD_CTX: RefCell<Option<ReqCtx>> = const { RefCell::new(None) };
}

pub fn set_version(v: &str) {
    let _ = VERSION.set(v.to_string());
}

pub fn current_ctx() -> Option<ReqCtx> {
    if let Some(c) = THREAD_CTX.with(|c| c.borrow().clone()) {
        return Some(c);
    }
    TASK_CTX.try_with(|c| c.clone()).ok()
}

/// 重い処理を別のスレッドで(要求の中で分かることを持って行く)。
pub async fn blocking<T: Send + 'static>(f: impl FnOnce() -> T + Send + 'static) -> Result<T, tokio::task::JoinError> {
    let ctx = current_ctx();
    tokio::task::spawn_blocking(move || {
        THREAD_CTX.with(|c| *c.borrow_mut() = ctx);
        let out = f();
        THREAD_CTX.with(|c| *c.borrow_mut() = None);
        out
    })
    .await
}

pub fn pc_name() -> String {
    logging::pc_name()
}

pub fn file_for_today() -> PathBuf {
    logging::current_dir().join(format!("{PREFIX}{}_{}{SUFFIX}", pc_name(), chrono::Local::now().format("%Y%m%d")))
}

// ------------------------------------------------------------------
// Python の json.dumps と同じ書き方
// ------------------------------------------------------------------
pub fn py_json(v: &Value) -> String {
    let mut s = String::new();
    write_json(&mut s, v, None, false, 0);
    s
}

/// Python `json.dumps(v, ensure_ascii=False, indent=n)`。
pub fn py_json_indent(v: &Value, indent: usize) -> String {
    let mut s = String::new();
    write_json(&mut s, v, Some(indent), false, 0);
    s
}

/// Python `json.dumps(v, sort_keys=True, ensure_ascii=False)`。
pub fn py_json_sorted(v: &Value) -> String {
    let mut s = String::new();
    write_json(&mut s, v, None, true, 0);
    s
}

fn write_str(out: &mut String, s: &str) {
    out.push('"');
    for ch in s.chars() {
        match ch {
            '"' => out.push_str("\\\""),
            '\\' => out.push_str("\\\\"),
            '\n' => out.push_str("\\n"),
            '\r' => out.push_str("\\r"),
            '\t' => out.push_str("\\t"),
            '\u{8}' => out.push_str("\\b"),
            '\u{c}' => out.push_str("\\f"),
            c if (c as u32) < 0x20 => out.push_str(&format!("\\u{:04x}", c as u32)),
            c => out.push(c),
        }
    }
    out.push('"');
}

fn write_json(out: &mut String, v: &Value, indent: Option<usize>, sort: bool, level: usize) {
    let newline = |out: &mut String, lv: usize| {
        if let Some(n) = indent {
            out.push('\n');
            out.push_str(&" ".repeat(n * lv));
        }
    };
    let sep = if indent.is_some() { "," } else { ", " };
    match v {
        Value::Null => out.push_str("null"),
        Value::Bool(b) => out.push_str(if *b { "true" } else { "false" }),
        Value::Number(n) => {
            if let Some(i) = n.as_i64() {
                out.push_str(&i.to_string());
            } else if let Some(u) = n.as_u64() {
                out.push_str(&u.to_string());
            } else {
                let f = n.as_f64().unwrap_or(0.0);
                out.push_str(&match f {
                    f if f.is_nan() => "NaN".to_string(),
                    f if f == f64::INFINITY => "Infinity".to_string(),
                    f if f == f64::NEG_INFINITY => "-Infinity".to_string(),
                    f => crate::pyval::py_float(f),
                });
            }
        }
        Value::String(s) => write_str(out, s),
        Value::Array(a) => {
            if a.is_empty() {
                out.push_str("[]");
                return;
            }
            out.push('[');
            for (i, x) in a.iter().enumerate() {
                if i > 0 {
                    out.push_str(sep);
                }
                newline(out, level + 1);
                write_json(out, x, indent, sort, level + 1);
            }
            newline(out, level);
            out.push(']');
        }
        Value::Object(m) => {
            if m.is_empty() {
                out.push_str("{}");
                return;
            }
            out.push('{');
            let mut items: Vec<(&String, &Value)> = m.iter().collect();
            if sort {
                items.sort_by(|a, b| a.0.cmp(b.0));
            }
            for (i, (k, x)) in items.into_iter().enumerate() {
                if i > 0 {
                    out.push_str(sep);
                }
                newline(out, level + 1);
                write_str(out, k);
                out.push_str(": ");
                write_json(out, x, indent, sort, level + 1);
            }
            newline(out, level);
            out.push('}');
        }
    }
}

// ------------------------------------------------------------------
fn secret_re() -> &'static Regex {
    static R: OnceLock<Regex> = OnceLock::new();
    R.get_or_init(|| Regex::new(r"(?i)pass|token|secret").unwrap())
}
fn token_in_url() -> &'static Regex {
    static R: OnceLock<Regex> = OnceLock::new();
    R.get_or_init(|| Regex::new(r#"([?&]t=)[^&\s#:'"]+"#).unwrap())
}

pub fn is_secret_name(name: &str) -> bool {
    secret_re().is_match(name)
}

/// 送った値などを、記録に残せる大きさに縮める。秘密は伏せる(Python `summarize`)。
pub fn summarize(value: &Value, depth: usize) -> Value {
    match value {
        Value::Object(m) => {
            let mut out = Map::new();
            for (i, (k, v)) in m.iter().enumerate() {
                if i >= MAX_ITEMS * 2 {
                    out.insert("…".into(), Value::String(format!("ほか {} 項目", m.len() - i)));
                    break;
                }
                out.insert(k.clone(), if is_secret_name(k) { Value::String("***".into()) } else { summarize(v, depth + 1) });
            }
            Value::Object(out)
        }
        Value::Array(a) => {
            if depth >= 2 || a.len() > MAX_ITEMS {
                let head: Vec<Value> = if depth < 2 { a.iter().take(3).map(|v| summarize(v, depth + 1)).collect() } else { vec![] };
                if head.is_empty() {
                    json!({"件数": a.len()})
                } else {
                    json!({"件数": a.len(), "先頭": head})
                }
            } else {
                Value::Array(a.iter().map(|v| summarize(v, depth + 1)).collect())
            }
        }
        Value::String(s) => {
            let s = token_in_url().replace_all(s, "${1}***").into_owned();
            let n = s.chars().count();
            if n <= MAX_TEXT {
                Value::String(s)
            } else {
                Value::String(format!("{}…(全 {n} 字)", s.chars().take(MAX_TEXT).collect::<String>()))
            }
        }
        other => other.clone(),
    }
}

/// URL から起動トークン(`t=`)を外す。
pub fn clean_path(text: &str) -> String {
    let Some((head, query)) = text.split_once('?') else { return text.to_string() };
    let kept: Vec<&str> = query.split('&').filter(|p| !p.is_empty() && !p.starts_with("t=")).collect();
    if kept.is_empty() { head.to_string() } else { format!("{head}?{}", kept.join("&")) }
}

/// 出来事を 1 行残す。戻り値は残した中身。**失敗しても何も起こさない。**
pub fn event(ev: &str, msg: &str, level: &str, data: Option<Value>, fields: &[(&str, Value)]) -> Value {
    event_full(ev, msg, level, data, fields, None)
}

/// 例外つき(Python の exc=)。トレースバックは Rust には無いので空。
pub fn event_exc(ev: &str, msg: &str, level: &str, data: Option<Value>, fields: &[(&str, Value)], exc_type: &str) -> Value {
    event_full(ev, msg, level, data, fields, Some((exc_type, msg)))
}

/// 例外の文が出来事の文と違うとき(Python `trace.event(..., exc=exc)` の `exc.msg` は `str(exc)`)。
pub fn event_exc_msg(ev: &str, msg: &str, level: &str, data: Option<Value>, fields: &[(&str, Value)], exc_type: &str, exc_msg: &str) -> Value {
    event_full(ev, msg, level, data, fields, Some((exc_type, exc_msg)))
}

fn event_full(ev: &str, msg: &str, level: &str, data: Option<Value>, fields: &[(&str, Value)], exc: Option<(&str, &str)>) -> Value {
    let mut rec = Map::new();
    rec.insert("t".into(), json!(chrono::Local::now().format("%Y-%m-%dT%H:%M:%S%.3f").to_string()));
    rec.insert("lv".into(), json!(level));
    rec.insert("ev".into(), json!(ev));
    if let Some(c) = current_ctx() {
        rec.insert("rid".into(), json!(c.rid));
        rec.insert("sid".into(), json!(c.sid));
        rec.insert("path".into(), json!(c.path));
        rec.insert("method".into(), json!(c.method));
    }
    for (k, v) in fields {
        if !v.is_null() {
            rec.insert(k.to_string(), v.clone());
        }
    }
    rec.insert("pc".into(), json!(pc_name()));
    rec.insert("ver".into(), json!(VERSION.get().cloned().unwrap_or_default()));
    rec.insert("tool".into(), json!(logging::TOOL_LOG_NAME));
    if !msg.is_empty() {
        rec.insert("msg".into(), summarize(&json!(msg), 0));
    }
    if let Some(d) = data {
        rec.insert("data".into(), summarize(&d, 0));
    }
    if let Some((t, m)) = exc {
        rec.insert("exc".into(), json!({"type": t, "msg": summarize(&json!(m), 0), "tb": []}));
    }
    let rec = Value::Object(rec);
    if !logging::is_ready() {
        return rec;
    }
    let line = py_json(&rec);
    let path = file_for_today();
    let _g = LOCK.lock().unwrap_or_else(|e| e.into_inner());
    if let Some(p) = path.parent() {
        let _ = std::fs::create_dir_all(p);
    }
    if let Ok(mut f) = std::fs::OpenOptions::new().create(true).append(true).open(&path) {
        let _ = std::io::Write::write_all(&mut f, format!("{line}\n").as_bytes());
    }
    rec
}

// ------------------------------------------------------------------
// 前の版の場所・名前(移さない・もう書かない。読む・片付けるときだけ見る)
// ------------------------------------------------------------------
fn legacy_dirs() -> Vec<PathBuf> {
    let now = logging::current_dir();
    let mut out: Vec<PathBuf> = vec![];
    for dir in [&now, &logging::default_dir()] {
        let Some(base) = dir.parent() else { continue };
        for d in [base.to_path_buf(), base.join(LEGACY_TOOL_DIR)] {
            if d != now && !out.contains(&d) {
                out.push(d);
            }
        }
    }
    out
}

fn name_pattern(prefix: &str) -> Regex {
    Regex::new(&format!(r"^{}(?P<pc>.+)_(?P<day>\d{{8}}){}$", regex::escape(prefix), regex::escape(SUFFIX))).unwrap()
}

static NOW_NAME: LazyLock<Regex> = LazyLock::new(|| name_pattern(PREFIX));
static OLD_NAME: LazyLock<Regex> = LazyLock::new(|| name_pattern(LEGACY_PREFIX));
static SHARED_NAME: LazyLock<Regex> = LazyLock::new(|| name_pattern(SHARED_LEGACY_PREFIX));

// ------------------------------------------------------------------
// 読む(設定「記録」の画面)
// ------------------------------------------------------------------
/// 直近 `days` 日の記録ファイル(この PC 以外のものも)。前の版の場所・名前のこのツールの記録も。
/// ほかのツールのフォルダ(dbviewer・nippou …)は見ない。
pub fn files(days: i64) -> Vec<PathBuf> {
    let since = (chrono::Local::now().date_naive() - chrono::Duration::days(days.max(1) - 1)).format("%Y%m%d").to_string();
    let mut out: Vec<PathBuf> = vec![];
    let mut scan = |folder: PathBuf, pats: &[&Regex]| {
        for e in std::fs::read_dir(folder).into_iter().flatten().flatten() {
            let name = e.file_name().to_string_lossy().into_owned();
            let hit = pats.iter().any(|p| p.captures(&name).is_some_and(|m| &m["day"] >= since.as_str()));
            if hit && !out.contains(&e.path()) {
                out.push(e.path());
            }
        }
    };
    scan(logging::current_dir(), &[&NOW_NAME]);
    for d in legacy_dirs() {
        scan(d, &[&OLD_NAME, &SHARED_NAME]);
    }
    out.sort_by_key(|p| crate::pyval::name_of(p));
    out
}

/// 0.2.0 までの共有の名前のファイル(db-viewer も書いた)では、このツールの版が書いた行だけ。
fn ours(shared: bool, m: &Map<String, Value>) -> bool {
    !shared || (m.get("tool").is_none_or(|t| t == logging::TOOL_LOG_NAME) && LEGACY_SHARED_VERSIONS.contains(&m.get("ver").map(crate::pyval::str_of).unwrap_or_default().as_str()))
}

fn lines_of(paths: &[PathBuf]) -> Vec<Map<String, Value>> {
    let mut out = vec![];
    for p in paths {
        let Ok(bytes) = std::fs::read(p) else { continue };
        let shared = SHARED_NAME.is_match(&crate::pyval::name_of(p));
        for line in String::from_utf8_lossy(&bytes).split('\n').map(crate::pyval::strip).filter(|l| !l.is_empty()) {
            if let Ok(Value::Object(m)) = serde_json::from_str::<Value>(line) {
                if ours(shared, &m) {
                    out.push(m);
                }
            }
        }
    }
    out.sort_by_cached_key(|m| m.get("t").map(crate::pyval::str_of).unwrap_or_default());
    out
}

/// 新しい順(Python `read(days, only_problems=…, limit=…)`。言葉での絞り込みは R8)。
pub fn read(days: i64, only_problems: bool, limit: usize) -> Vec<Map<String, Value>> {
    read_q(days, only_problems, "", limit)
}

/// 新しい順。`q` は記録番号・利用者・PC・種類・文言・中身のどれかに含まれる言葉(空白で区切ると全部を含むもの)。
pub fn read_q(days: i64, only_problems: bool, q: &str, limit: usize) -> Vec<Map<String, Value>> {
    let mut recs = lines_of(&files(days));
    if only_problems {
        recs.retain(|r| matches!(r.get("lv").and_then(Value::as_str), Some("WARN") | Some("ERROR")));
    }
    let words: Vec<String> = q.split_whitespace().map(|w| w.to_lowercase()).collect();
    if !words.is_empty() {
        recs.retain(|r| {
            let text = py_json(&Value::Object(r.clone())).to_lowercase();
            words.iter().all(|w| text.contains(w))
        });
    }
    recs.reverse();
    recs.truncate(limit.max(1));
    recs
}

/// 記録ファイルの名前から PC 名(前の版の名前も)。
pub fn pc_of(p: &std::path::Path) -> String {
    let name = crate::pyval::name_of(p);
    [&NOW_NAME, &OLD_NAME, &SHARED_NAME].iter().find_map(|pat| pat.captures(&name).map(|m| m["pc"].to_string())).unwrap_or_default()
}

fn iso(v: Option<&Value>) -> Option<chrono::NaiveDateTime> {
    let s = match v {
        Some(Value::String(s)) => s.clone(),
        Some(v) => crate::pyval::str_of(v),
        None => "None".into(),
    };
    for f in ["%Y-%m-%dT%H:%M:%S%.f", "%Y-%m-%dT%H:%M:%S", "%Y-%m-%d %H:%M:%S%.f", "%Y-%m-%d %H:%M:%S", "%Y-%m-%dT%H:%M"] {
        if let Ok(t) = chrono::NaiveDateTime::parse_from_str(&s, f) {
            return Some(t);
        }
    }
    chrono::NaiveDate::parse_from_str(&s, "%Y-%m-%d").ok().and_then(|d| d.and_hms_opt(0, 0, 0))
}

/// Python `datetime.fromisoformat(t)`(読めなければ None)。
pub fn parse_iso(v: Option<&Value>) -> Option<chrono::NaiveDateTime> {
    iso(v)
}

/// 記録番号の出来事と、その前後(同じ画面・同じ PC の ±15 分。直近 30 日)。見つからなければ None。
/// 最初の 1 行の時刻が読めなければ Err(Python では例外)。
pub fn chain(rid: &str) -> Result<Option<Vec<Map<String, Value>>>, String> {
    let recs = lines_of(&files(30));
    let Some(first) = recs.iter().find(|r| r.get("rid").and_then(Value::as_str) == Some(rid)).cloned() else { return Ok(None) };
    let t0 = iso(first.get("t")).ok_or_else(|| format!("Invalid isoformat string: {}", crate::pyval::repr(first.get("t").unwrap_or(&Value::Null))))?;
    let (lo, hi) = (t0 - chrono::Duration::minutes(15), t0 + chrono::Duration::minutes(15));
    let s = |m: &Map<String, Value>, k: &str| m.get(k).filter(|v| crate::pyval::truthy(Some(v))).map(crate::pyval::str_of).unwrap_or_default();
    let (sid, pc) = (s(&first, "sid"), s(&first, "pc"));
    let near = |r: &Map<String, Value>| {
        let Some(t) = iso(r.get("t")) else { return false };
        if t < lo || t > hi {
            return false;
        }
        if r.get("rid").and_then(Value::as_str) == Some(rid) {
            return true;
        }
        // Python `r.get("pc") != pc`(pc は最初の行の PC 名。無ければ "")
        if r.get("pc") != Some(&json!(pc)) {
            return false;
        }
        // 同じ画面の出来事、画面の無い出来事(長時間処理・起動終了)
        (!sid.is_empty() && r.get("sid") == Some(&json!(sid))) || !crate::pyval::truthy(r.get("sid"))
    };
    Ok(Some(recs.iter().filter(|r| near(r)).cloned().collect()))
}

/// この PC の、このツールの古いログを消す。消した数。0.2.0 までの `記録_…` は db-viewer と同じファイルなので消さない。
pub fn cleanup(keep_days: i64) -> usize {
    if keep_days <= 0 {
        return 0;
    }
    let Some(limit) = chrono::Duration::try_days(keep_days).and_then(|d| chrono::Local::now().date_naive().checked_sub_signed(d)) else { return 0 };
    let limit = limit.format("%Y%m%d").to_string();
    let me = regex::escape(&pc_name());
    let pat = |s: String| Regex::new(&s).unwrap();
    let now = [pat(format!(r"^{PREFIX}{me}_(\d{{8}})\.jsonl$")), pat(format!(r"^{}_{me}_(\d{{8}})\.log$", logging::TOOL_LOG_NAME))];
    let old = [
        pat(format!(r"^{LEGACY_PREFIX}{me}_(\d{{8}})\.jsonl$")),
        pat(format!(r"^{LEGACY_TOOL_DIR}_{me}_(\d{{8}})\.log$")),
        pat(format!(r"^format_converter_{me}_(\d{{8}})\.log$")),
        pat(r"^format_converter_(\d{8})\.log$".into()),
    ];
    let mut gone = 0;
    let mut sweep = |folder: PathBuf, pats: &[Regex]| {
        for e in std::fs::read_dir(folder).into_iter().flatten().flatten() {
            let name = e.file_name().to_string_lossy().into_owned();
            if pats.iter().any(|p| p.captures(&name).is_some_and(|m| &m[1] < limit.as_str())) && std::fs::remove_file(e.path()).is_ok() {
                gone += 1;
            }
        }
    };
    sweep(logging::current_dir(), &now);
    for d in legacy_dirs() {
        sweep(d, &old);
    }
    gone
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn json_like_python() {
        let v = json!({"a": 1, "b": [1.0, "x\"\n\u{1}", null, true], "c": {"日本": 0.1}});
        assert_eq!(py_json(&v), r#"{"a": 1, "b": [1.0, "x\"\n\u0001", null, true], "c": {"日本": 0.1}}"#);
    }

    #[test]
    fn summarize_like_python() {
        let long: Vec<Value> = (0..25).map(|i| json!(i)).collect();
        assert_eq!(summarize(&json!({"password": "x", "l": long}), 0), json!({"password": "***", "l": {"件数": 25, "先頭": [0, 1, 2]}}));
        assert_eq!(summarize(&json!([[[1]]]), 0), json!([[{"件数": 1}]]));
        assert_eq!(summarize(&json!("/list?t=abc&x=1"), 0), json!("/list?t=***&x=1"));
        assert_eq!(clean_path("/list?t=abc&x=1"), "/list?x=1");
        assert_eq!(clean_path("/list?t=abc"), "/list");
    }
}

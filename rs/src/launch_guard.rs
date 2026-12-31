//! 多重起動の守り。
//!
//! - `<ローカル領域>\runtime\app.lock` … デスクトップ版とブラウザ版を同時に動かさない OS の錠(持ち主は `app_owner.json`)
//! - `<ローカル領域>\runtime\main.lock` … 待ち受けの記録。0.2.4 まで(Python 版)と**同じファイル・同じ書式**なので、
//!   どちらが先に動いていても、もう片方が気づける

use crate::app_config::AppConfig;
use crate::procinfo;
use serde::{Deserialize, Serialize};
use serde_json::{json, Value};
use std::fs::{File, OpenOptions};
use std::io::{Read, Write};
use std::net::{SocketAddr, TcpStream};
use std::path::{Path, PathBuf};
use std::time::{Duration, SystemTime, UNIX_EPOCH};

const LOGGER: &str = "launch_guard";
const MODE: &str = "main";
const OWNER_TOLERANCE_SEC: f64 = 2.0;
const HTTP_TIMEOUT: Duration = Duration::from_millis(1500);

/// 待ち受けの記録(main.lock)
#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct LockInfo {
    pub app_id: String,
    pub mode: String,
    pub pid: u32,
    /// 0 = 起動中(まだポートが決まっていない)
    pub port: u16,
    pub url: String,
    pub started_at: f64,
    /// 動いている実行ファイル(Python 版では python.exe)
    #[serde(default)]
    pub python: String,
    #[serde(default)]
    pub app_root: String,
    #[serde(default)]
    pub token: String,
    /// プロセスの起動時刻(0.2.3 までの記録には無い = 0)
    #[serde(default)]
    pub proc_started: f64,
}

/// いまの時刻(エポック秒)
pub fn now() -> f64 {
    SystemTime::now().duration_since(UNIX_EPOCH).map(|d| d.as_secs_f64()).unwrap_or(0.0)
}

/// PID と起動時刻が両方合う = 書いた本人が生きている(確か)。
pub fn owner_verified(pid: u32, proc_started: f64) -> bool {
    proc_started != 0.0 && pid != 0 && procinfo::start_epoch(pid).is_some_and(|t| (t - proc_started).abs() <= OWNER_TOLERANCE_SEC)
}

/// ロックを書いたプロセスがまだ居るか。PID は使い回されるので、起動時刻でも確かめる。
fn lock_owner_alive(i: &LockInfo) -> bool {
    if i.proc_started != 0.0 {
        return owner_verified(i.pid, i.proc_started);
    }
    // 起動時刻の無い古い記録: 書いた時刻より後に起動したプロセスは本人ではない
    procinfo::is_alive(i.pid) && !procinfo::start_epoch(i.pid).is_some_and(|t| i.started_at != 0.0 && t > i.started_at + OWNER_TOLERANCE_SEC)
}

/// 127.0.0.1 へ 1 回だけ(プロキシを通さない。標準の TCP だけ)。(状態, 本文の JSON)
pub fn http(port: u16, method: &str, path: &str, token: &str, body: &str) -> Option<(u16, Value)> {
    let addr: SocketAddr = ([127, 0, 0, 1], port).into();
    let mut s = TcpStream::connect_timeout(&addr, HTTP_TIMEOUT).ok()?;
    s.set_read_timeout(Some(HTTP_TIMEOUT)).ok()?;
    s.set_write_timeout(Some(HTTP_TIMEOUT)).ok()?;
    let head = format!("{method} {path} HTTP/1.1\r\nHost: 127.0.0.1:{port}\r\nX-Tool-Token: {token}\r\nContent-Type: application/json\r\nContent-Length: {}\r\nConnection: close\r\n\r\n", body.len());
    s.write_all((head + body).as_bytes()).ok()?;
    let mut buf = Vec::new();
    let _ = s.read_to_end(&mut buf);
    let text = String::from_utf8_lossy(&buf);
    let (head, body) = text.split_once("\r\n\r\n")?;
    let status = head.split(' ').nth(1)?.parse().ok()?;
    // chunked で返ってきても JSON の { から } までを拾う
    let json = body.find('{').zip(body.rfind('}')).and_then(|(a, b)| serde_json::from_str(&body[a..=b]).ok()).unwrap_or(Value::Null);
    Some((status, json))
}

fn read_lock(path: &Path) -> Option<LockInfo> {
    serde_json::from_str(&std::fs::read_to_string(path).ok()?).ok()
}

pub struct Guard {
    conf: AppConfig,
}

impl Guard {
    pub fn new(conf: AppConfig) -> Self {
        Guard { conf }
    }

    fn runtime(&self, name: &str) -> PathBuf {
        self.conf.local_dir("runtime").join(name)
    }

    /// 動いている Python 版(0.2.4 まで)。Store 版の Python が振り替えた場所の記録も見る
    pub fn old_version(&self) -> Option<LockInfo> {
        let own = self.runtime("main.lock");
        let moved = crate::store_migrate::redirected_roots(&self.conf).into_iter().map(|d| d.join("runtime").join("main.lock"));
        std::iter::once(own).chain(moved).filter_map(|p| read_lock(&p)).find(|i| {
            if i.pid == std::process::id() || !lock_owner_alive(i) || self.is_rust(i.pid) {
                return false;
            }
            if i.port == 0 {
                return true; // 起動の途中
            }
            // 起動時刻の無い記録は、番号の使い回しかもしれないので、答えでも確かめる
            i.proc_started != 0.0 || http(i.port, "GET", "/api/health", "", "").is_some_and(|(_, h)| h["app_id"] == json!(self.conf.app_id()))
        })
    }

    /// この exe(Rust 版)が書いた記録か。錠の持ち主と同じ番号なら Rust 版
    fn is_rust(&self, pid: u32) -> bool {
        std::fs::read_to_string(self.runtime("app_owner.json")).ok().and_then(|t| serde_json::from_str::<Value>(&t).ok()).is_some_and(|v| v["pid"] == json!(pid))
    }

    /// 待ち受けの記録を書く(ブラウザ版)
    pub fn write_lock(&self, port: u16, token: &str) {
        let info = LockInfo {
            app_id: self.conf.app_id(),
            mode: MODE.into(),
            pid: std::process::id(),
            port,
            url: format!("http://127.0.0.1:{port}/"),
            started_at: now(),
            python: std::env::current_exe().map(|p| p.display().to_string()).unwrap_or_default(),
            app_root: crate::app_config::app_root().display().to_string(),
            token: token.into(),
            proc_started: procinfo::own_start_epoch(),
        };
        let path = self.runtime("main.lock");
        let _ = std::fs::write(&path, crate::user_settings::to_python_json(&json!(info)));
        crate::logging::info(LOGGER, &format!("ロックを書きました: {} (pid={} port={port})", path.display(), info.pid));
    }

    /// 自分のロックだけを消す(終わるとき)。
    pub fn release_own_lock(&self) {
        let path = self.runtime("main.lock");
        if read_lock(&path).is_some_and(|i| i.pid == std::process::id()) && std::fs::remove_file(&path).is_ok() {
            crate::logging::info(LOGGER, "ロックを消しました");
        }
    }

    /// ブラウザ版とデスクトップ版を同時に動かさない OS の錠。取れたら握ったままのファイルを返す。
    pub fn hold_app_lock(&self, kind: &str) -> Result<Option<File>, String> {
        let path = self.runtime("app.lock");
        let _ = std::fs::create_dir_all(path.parent().unwrap());
        let f = match OpenOptions::new().create(true).append(true).read(true).open(&path) {
            Ok(f) => f,
            Err(e) => {
                crate::logging::warn(LOGGER, &format!("同時起動の錠を作れませんでした: {}", crate::logging::os_error_text(&e, &path)));
                return Ok(None);
            }
        };
        if f.try_lock().is_err() {
            return Err(self.other_running_message(kind));
        }
        let owner = json!({"kind": kind, "pid": std::process::id(), "started_at": now(), "proc_started": procinfo::own_start_epoch(),
            "app_root": crate::app_config::app_root().display().to_string()});
        let _ = std::fs::write(self.runtime("app_owner.json"), owner.to_string());
        crate::logging::info(LOGGER, &format!("同時起動の錠を取りました: {} ({})", path.display(), crate::control::mode_label(Some(kind))));
        Ok(Some(f))
    }

    fn other_running_message(&self, kind: &str) -> String {
        let owner: Value = std::fs::read_to_string(self.runtime("app_owner.json")).ok().and_then(|t| serde_json::from_str(&t).ok()).unwrap_or_default();
        let other = owner["kind"].as_str().unwrap_or(if kind == "browser" { "desktop" } else { "browser" });
        let since = owner["started_at"].as_f64().and_then(|t| chrono::DateTime::from_timestamp(t as i64, 0)).map(|d| d.with_timezone(&chrono::Local).format("(%H:%M から)").to_string()).unwrap_or_default();
        let label = |k: &str| crate::control::mode_label(Some(k));
        format!("{}の{}がもう動いています{since}。{}とは同時に使えないので、開くのをやめました。", self.conf.display_name(), label(other), label(kind))
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn guard(dir: &Path) -> Guard {
        std::env::set_var("FORMAT_CONVERTER_LOCAL_DIR", dir);
        std::fs::create_dir_all(dir.join("runtime")).unwrap();
        Guard::new(AppConfig::load_from(&dir.join("none.json")))
    }

    fn lock(pid: u32, proc_started: f64) -> String {
        json!({"app_id": "nlm.excel-format-converter", "mode": "main", "pid": pid, "port": 0, "url": "", "started_at": 1.5, "proc_started": proc_started}).to_string()
    }

    #[test]
    fn running_python_version_is_found_and_reused_pid_is_not() {
        let _env = crate::env_lock();
        let d = tempfile::tempdir().unwrap();
        let g = guard(d.path());
        assert!(g.old_version().is_none());
        let mut child = std::process::Command::new(if cfg!(windows) { "ping" } else { "sleep" }).args(if cfg!(windows) { vec!["-n", "20", "127.0.0.1"] } else { vec!["20"] }).stdout(std::process::Stdio::null()).spawn().unwrap();
        let started = procinfo::start_epoch(child.id()).unwrap();
        let file = d.path().join("runtime").join("main.lock");
        std::fs::write(&file, lock(child.id(), started)).unwrap();
        assert_eq!(g.old_version().map(|i| i.pid), Some(child.id()));
        // 番号は同じだが起動時刻が違う = 使い回された番号
        std::fs::write(&file, lock(child.id(), started - 3600.0)).unwrap();
        assert!(g.old_version().is_none());
        // 起動時刻なしの古い記録: 書いた時刻より後に起動したプロセスは本人ではない
        std::fs::write(&file, lock(child.id(), 0.0)).unwrap();
        assert!(g.old_version().is_none());
        let _ = child.kill();
        let _ = child.wait();
    }
}

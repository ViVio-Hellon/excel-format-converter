//! アプリ固有値の唯一の出どころ(`config/app.json`)。Python 版 `format_converter/app_config.py` と同じ決まり。
//!
//! - 壊れていても止めず、既定値で続ける(読めなかった理由は `load_error` に残す)
//! - ローカル領域: `FORMAT_CONVERTER_LOCAL_DIR` → `%LOCALAPPDATA%\<local_dir_name>` → XDG → `~/.local/share/<name>`

use serde_json::Value;
use std::path::{Path, PathBuf};
use std::sync::OnceLock;

pub const VERSION_PREFIX: &str = "VER";
pub const LOCAL_SUBDIRS: [&str; 8] = ["runtime", "logs", "pycache", "cache", "work", "backup", "data", "output"];

#[derive(Debug, Clone)]
pub struct AppConfig {
    pub raw: Value,
    pub path: PathBuf,
    pub load_error: String,
}

/// 既定値は、exe に埋め込んだ config/app.json(exe だけを置いた場所でも同じ値で動く)。
fn defaults() -> Value {
    serde_json::from_str(include_str!("../../config/app.json")).expect("config/app.json")
}

/// 既定値の上に、読めた値を重ねる(Python の `_merge` と同じく、辞書は中まで重ねる)。
fn merge(base: &mut Value, over: &Value) {
    match (base, over) {
        (Value::Object(b), Value::Object(o)) => {
            for (k, v) in o {
                match b.get_mut(k) {
                    Some(slot) if slot.is_object() && v.is_object() => merge(slot, v),
                    _ => {
                        b.insert(k.clone(), v.clone());
                    }
                }
            }
        }
        (b, o) => *b = o.clone(),
    }
}

/// アプリのフォルダ(config/・app/ がある所)。`FORMAT_CONVERTER_APP_ROOT` → exe の場所から上へ探す → exe のフォルダ。
pub fn app_root() -> PathBuf {
    static ROOT: OnceLock<PathBuf> = OnceLock::new();
    ROOT.get_or_init(|| {
        if let Ok(v) = std::env::var("FORMAT_CONVERTER_APP_ROOT") {
            if !v.trim().is_empty() {
                return PathBuf::from(v.trim());
            }
        }
        if let Ok(exe) = std::env::current_exe() {
            let mut dir = exe.parent().map(Path::to_path_buf);
            while let Some(d) = dir {
                if d.join("config").join("app.json").is_file() {
                    return d;
                }
                dir = d.parent().map(Path::to_path_buf);
            }
        }
        // config/ の無い所に exe だけを置いた: exe のあるフォルダ
        std::env::current_exe().ok().and_then(|e| e.parent().map(Path::to_path_buf)).unwrap_or_else(|| PathBuf::from("."))
    })
    .clone()
}

/// 配布物に添えたファイル(原紙・Excel ブリッジ)。アプリのフォルダに無ければ、exe に埋め込んだものを
/// ローカル領域の cache に書き出して使う(どちらも Excel / cscript がファイルとして開くもの)。
pub fn asset(conf: &AppConfig, rel: &str) -> PathBuf {
    let beside = rel.split('/').fold(app_root(), |p, s| p.join(s));
    if beside.is_file() {
        return beside;
    }
    let data: &[u8] = match rel {
        TEMPLATE_REL => include_bytes!("../../templates_xlsx/原紙_作業標準.xlsx"),
        BRIDGE_REL => include_bytes!("../../excel_bridge/bridge.vbs"),
        _ => return beside,
    };
    let out = rel.split('/').fold(conf.local_dir("cache").join("assets"), |p, s| p.join(s));
    if std::fs::read(&out).map(|now| now != data).unwrap_or(true) {
        let _ = out.parent().map(std::fs::create_dir_all);
        if let Err(e) = std::fs::write(&out, data) {
            crate::logging::warn("app_config", &format!("添付のファイルを書き出せませんでした: {}", crate::logging::os_error_text(&e, &out)));
        }
    }
    out
}

pub const TEMPLATE_REL: &str = "templates_xlsx/原紙_作業標準.xlsx";
pub const BRIDGE_REL: &str = "excel_bridge/bridge.vbs";

pub fn config_path() -> PathBuf {
    match std::env::var("FORMAT_CONVERTER_APP_CONFIG") {
        Ok(v) if !v.trim().is_empty() => PathBuf::from(v.trim()),
        _ => app_root().join("config").join("app.json"),
    }
}

impl AppConfig {
    pub fn load_from(path: &Path) -> AppConfig {
        let mut conf = defaults();
        let mut load_error = String::new();
        match std::fs::read_to_string(path) {
            Ok(text) => match serde_json::from_str::<Value>(text.trim_start_matches('\u{feff}')) {
                Ok(v) if v.is_object() => merge(&mut conf, &v),
                Ok(_) => load_error = format!("設定ファイルを読めませんでした ({}): トップレベルがオブジェクトではありません", path.display()),
                Err(e) => load_error = format!("設定ファイルを読めませんでした ({}): {e}", path.display()),
            },
            Err(_) => load_error = format!("設定ファイルがありません: {}", path.display()),
        }
        AppConfig { raw: conf, path: path.to_path_buf(), load_error }
    }

    pub fn load() -> AppConfig {
        Self::load_from(&config_path())
    }

    fn s(&self, ptr: &str) -> String {
        match self.raw.pointer(ptr) {
            Some(Value::String(s)) => s.clone(),
            Some(v) => v.to_string(),
            None => String::new(),
        }
    }
    fn n(&self, ptr: &str, default: i64) -> i64 {
        self.raw.pointer(ptr).and_then(|v| v.as_i64().or_else(|| v.as_str()?.parse().ok())).unwrap_or(default)
    }

    pub fn app_id(&self) -> String { self.s("/app_id") }
    pub fn display_name(&self) -> String { self.s("/display_name") }
    pub fn version(&self) -> String { self.s("/version") }
    pub fn version_label(&self) -> String { format!("{VERSION_PREFIX}{}", self.version()) }
    pub fn host(&self) -> String { self.s("/server/host") }
    pub fn health_poll_seconds(&self) -> i64 { self.n("/monitoring/health_poll_seconds", 15) }
    pub fn job_poll_ms(&self) -> i64 { self.n("/monitoring/job_poll_ms", 300) }
    pub fn local_dir_name(&self) -> String { self.s("/local_dir_name") }

    pub fn local_root(&self) -> PathBuf {
        if let Ok(v) = std::env::var("FORMAT_CONVERTER_LOCAL_DIR") {
            if !v.trim().is_empty() {
                return PathBuf::from(v.trim());
            }
        }
        let name = self.local_dir_name();
        if let Ok(base) = std::env::var("LOCALAPPDATA") {
            if !base.is_empty() {
                return PathBuf::from(base).join(name);
            }
        }
        if let Ok(xdg) = std::env::var("XDG_DATA_HOME") {
            if !xdg.is_empty() {
                return PathBuf::from(xdg).join(name);
            }
        }
        let home = std::env::var("HOME").or_else(|_| std::env::var("USERPROFILE")).unwrap_or_else(|_| ".".into());
        PathBuf::from(home).join(".local").join("share").join(name)
    }

    pub fn local_dir(&self, name: &str) -> PathBuf {
        assert!(LOCAL_SUBDIRS.contains(&name), "未知のローカル領域: {name}");
        self.local_root().join(name)
    }

    pub fn ensure_local_dirs(&self) {
        for n in LOCAL_SUBDIRS {
            let _ = std::fs::create_dir_all(self.local_dir(n));
        }
    }

    /// この PC の設定ファイル(Python 版と同じ場所: `FORMAT_CONVERTER_CONFIG_PATH` → ローカル領域 data/user_config.json)。
    fn env_or(&self, key: &str, default: PathBuf) -> PathBuf {
        std::env::var(key).ok().filter(|v| !v.trim().is_empty()).map(|v| PathBuf::from(v.trim())).unwrap_or(default)
    }

    /// 作業用(Excel ブリッジの受け渡しファイル・送られたブック・最後の結果)
    pub fn work_dir(&self) -> PathBuf {
        self.env_or("FORMAT_CONVERTER_WORK_DIR", self.local_dir("work"))
    }

    pub fn user_config_path(&self) -> PathBuf {
        self.env_or("FORMAT_CONVERTER_CONFIG_PATH", self.local_dir("data").join("user_config.json"))
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn broken_file_falls_back_to_defaults() {
        let dir = tempfile::tempdir().unwrap();
        let p = dir.path().join("app.json");
        std::fs::write(&p, "{壊れた").unwrap();
        let c = AppConfig::load_from(&p);
        assert_eq!(c.app_id(), "nlm.excel-format-converter");
        assert!(c.load_error.contains("読めませんでした"));
    }

    #[test]
    fn real_file_values() {
        let dir = tempfile::tempdir().unwrap();
        let p = dir.path().join("app.json");
        std::fs::write(&p, r#"{"version":"1.2.3"}"#).unwrap();
        let c = AppConfig::load_from(&p);
        assert_eq!(c.version_label(), "VER1.2.3");
        assert_eq!(c.host(), "127.0.0.1"); // 書いていない値は既定値
    }
}

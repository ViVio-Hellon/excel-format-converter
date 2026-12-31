//! サーバ側のフォルダ参照(「参照…」)。
//! 返すのはフォルダの名前と、選べるファイルの名前だけ。中身は返さない。件数に上限を置く。

use serde_json::{json, Value};
use std::path::{Path, PathBuf};

const MAX_ENTRIES: usize = 300;

fn entry(name: &str, path: &str, is_dir: bool) -> Value {
    json!({"name": name, "path": path, "is_dir": is_dir})
}

#[cfg(not(windows))]
fn home() -> PathBuf {
    std::env::var("HOME").map(PathBuf::from).unwrap_or_else(|_| PathBuf::from("/"))
}

fn roots() -> Vec<Value> {
    let mut out = Vec::new();
    #[cfg(windows)]
    for letter in 'A'..='Z' {
        let drive = format!("{letter}:\\");
        if Path::new(&drive).exists() {
            out.push(entry(&format!("{letter}:"), &drive, true));
        }
    }
    #[cfg(not(windows))]
    for cand in [PathBuf::from("/"), home()] {
        let s = cand.display().to_string();
        out.push(entry(&s, &s, true));
    }
    out
}

/// `path_text` のフォルダを一覧する。ファイルは `suffixes`(小文字)のものだけ出す。
pub fn browse(path_text: &str, suffixes: &[&str]) -> Value {
    let mut out = json!({"path": path_text, "parent": "", "exists": false, "readable": false, "message": "",
                         "dirs": [], "files": [], "truncated": false, "roots": roots(), "relative_to": "", "picked": ""});
    if crate::pyval::strip(path_text).is_empty() {
        out["message"] = json!("フォルダを選んでください。");
        return out;
    }
    let root = crate::app_config::app_root();
    let mut path = crate::paths::resolve_dir(path_text, &root);
    if crate::paths::is_relative_setting(path_text) {
        out["relative_to"] = json!(root.display().to_string());
    }
    if path.exists() && !path.is_dir() {
        out["picked"] = json!(path.file_name().map(|n| n.to_string_lossy().into_owned()).unwrap_or_default());
        path = path.parent().map(Path::to_path_buf).unwrap_or(path);
    }
    out["path"] = json!(path.display().to_string());
    out["parent"] = json!(match path.parent() {
        Some(p) if !p.as_os_str().is_empty() && p != path => p.display().to_string(),
        _ => String::new(),
    });
    if !path.exists() {
        out["message"] = json!("そのフォルダはこのPCから見えません。");
        return out;
    }
    out["exists"] = json!(true);
    if !path.is_dir() {
        out["message"] = json!("フォルダではありません。");
        return out;
    }
    let mut entries: Vec<PathBuf> = match std::fs::read_dir(&path) {
        Ok(rd) => rd.flatten().map(|e| e.path()).collect(),
        Err(e) => {
            crate::logging::info("presenters.fs_browse", &format!("フォルダを読めません({}): {e}", path.display()));
            out["message"] = json!(format!("このフォルダを読めません({})。", crate::logging::strerror(&e)));
            return out;
        }
    };
    entries.sort_by_key(|p| p.file_name().map(|n| n.to_string_lossy().to_lowercase()).unwrap_or_default());
    out["readable"] = json!(true);
    let mut dirs = Vec::new();
    let mut files = Vec::new();
    let mut truncated = false;
    for e in entries {
        if dirs.len() + files.len() >= MAX_ENTRIES {
            truncated = true;
            break;
        }
        let name = e.file_name().map(|n| n.to_string_lossy().into_owned()).unwrap_or_default();
        let Ok(meta) = std::fs::metadata(&e) else { continue };
        if meta.is_dir() {
            dirs.push(entry(&name, &e.display().to_string(), true));
        } else {
            if suffixes.contains(&crate::pyval::suffix_of(&name).to_lowercase().as_str()) {
                files.push(entry(&name, &e.display().to_string(), false));
            }
        }
    }
    let mut message = String::new();
    if !files.is_empty() {
        message = format!("このフォルダに 選べるファイルが {} 件あります。", files.len());
    } else if dirs.is_empty() {
        message = "このフォルダは空です。".into();
    }
    if truncated {
        message += &format!("(先頭 {MAX_ENTRIES} 件まで表示しています)");
    }
    out["message"] = json!(message);
    out["dirs"] = Value::Array(dirs);
    out["files"] = Value::Array(files);
    out["truncated"] = json!(truncated);
    out
}

//! Microsoft Store 版の Python で動かしていた端末のデータを引き写す(1回だけ)。
//!
//! Store 版の Python は `%LOCALAPPDATA%` への書き込みを、自分専用の場所
//! `%LOCALAPPDATA%\Packages\PythonSoftwareFoundation.Python.<版>_<id>\LocalCache\Local\ExcelFormatConverter\`
//! へ振り替えていた。この exe からは本当の `%LOCALAPPDATA%\ExcelFormatConverter\` が見えるので、
//! そのままだと「設定も出力も消えた」ように見える。
//!
//! - 本当の置き場所に**無いファイルだけ**写す(ある物は上書きしない)。元は**消さない**
//! - 1回済ませたら印を置き、2度しない(あとで消した出力が、次の起動で戻ってこないように)

use crate::app_config::AppConfig;
use std::path::{Path, PathBuf};
use std::time::SystemTime;

/// 試験用の差し替え(Packages フォルダの場所)
pub const ENV_PACKAGES: &str = "FORMAT_CONVERTER_STORE_PACKAGES";
/// 写すもの(ローカル領域からの相対。ファイルかフォルダ)
const ITEMS: [&str; 5] = ["data", "output", "logs", "work/last_result.json", "cache/jobs.json"];
const MARK: &str = "data/store_migrated.txt";

fn packages_dir() -> Option<PathBuf> {
    let env = |k: &str| std::env::var(k).ok().filter(|v| !v.trim().is_empty()).map(|v| PathBuf::from(v.trim()));
    if let Some(p) = env(ENV_PACKAGES) {
        return Some(p);
    }
    // 置き場所を差し替えているとき(試験)は、この PC の本物を見に行かない
    if env("FORMAT_CONVERTER_LOCAL_DIR").is_some() {
        return None;
    }
    env("LOCALAPPDATA").map(|d| d.join("Packages"))
}

/// Store 版の振り替え先にある、このツールのローカル領域(新しく使われた順)
pub fn redirected_roots(conf: &AppConfig) -> Vec<PathBuf> {
    let mut found: Vec<(SystemTime, PathBuf)> = packages_dir()
        .and_then(|p| std::fs::read_dir(p).ok())
        .into_iter()
        .flatten()
        .flatten()
        .filter(|e| e.file_name().to_string_lossy().starts_with("PythonSoftwareFoundation.Python"))
        .map(|e| e.path().join("LocalCache").join("Local").join(conf.local_dir_name()))
        .filter(|d| d.is_dir())
        .map(|d| (["data/user_config.json", "cache/jobs.json"].iter().filter_map(|i| d.join(i).metadata().ok()?.modified().ok()).max().unwrap_or(SystemTime::UNIX_EPOCH), d))
        .collect();
    found.sort_by(|a, b| b.0.cmp(&a.0));
    found.into_iter().map(|(_, d)| d).collect()
}

/// 無いものだけ写す。写した数と、写せなかったものの理由
fn copy_missing(from: &Path, to: &Path, count: &mut usize, failed: &mut Vec<String>) {
    if from.is_dir() {
        for e in std::fs::read_dir(from).into_iter().flatten().flatten() {
            copy_missing(&e.path(), &to.join(e.file_name()), count, failed);
        }
    } else if from.is_file() && !to.exists() {
        let made = to.parent().map(std::fs::create_dir_all).unwrap_or(Ok(()));
        match made.and_then(|_| std::fs::copy(from, to)) {
            Ok(_) => *count += 1,
            Err(e) => failed.push(crate::logging::os_error_text(&e, to)),
        }
    }
}

/// 引き写す。写したら (元の場所, 写した数)
pub fn run(conf: &AppConfig) -> Option<(PathBuf, usize)> {
    let root = conf.local_root();
    let mark = root.join(MARK);
    if mark.exists() {
        return None;
    }
    let source = redirected_roots(conf).into_iter().find(|d| d != &root)?;
    let (mut count, mut failed) = (0, vec![]);
    for item in ITEMS {
        copy_missing(&source.join(item), &root.join(item), &mut count, &mut failed);
    }
    if !failed.is_empty() {
        // 次の起動でもう一度試す
        crate::logging::warn("store_migrate", &format!("前の版のデータを写せなかったものがあります: {}", failed.join(" / ")));
        return Some((source, count));
    }
    let _ = std::fs::write(&mark, format!("{}\n", source.display()));
    Some((source, count))
}

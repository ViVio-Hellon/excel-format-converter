//! この PC の設定(user_config.json。VBA `GetSetting`/`SaveSetting` の代替)。
//! 読み書きのたびにファイルを開くので、外から書き換えても次の読み取りで反映される。
//! 書式は Python 版と同じ(UTF-8・字下げ 2・日本語はそのまま・知らない鍵も残す)。
//! 書くときは隣に書いてから差し替える(途中で止まっても元の設定が残る)。

use serde_json::{Map, Value};
use std::path::{Path, PathBuf};
use std::sync::Mutex;

static LOCK: Mutex<()> = Mutex::new(());
const LOGGER: &str = "user_settings";

pub struct UserSettings {
    path: PathBuf,
}

/// Python の `json.dumps(data, ensure_ascii=False, indent=2)` と同じ形。
pub fn to_python_json(v: &Value) -> String {
    crate::trace::py_json_indent(v, 2)
}

impl UserSettings {
    pub fn new(path: PathBuf) -> Self {
        UserSettings { path }
    }

    pub fn path(&self) -> &Path {
        &self.path
    }

    /// 設定ファイル全体。壊れていても止めず、空扱いにする
    pub fn load_all(&self) -> Map<String, Value> {
        if !self.path.exists() {
            return Map::new();
        }
        let read = std::fs::read_to_string(&self.path).map_err(|e| crate::logging::os_error_text(&e, &self.path)).and_then(|t| serde_json::from_str::<Value>(&t).map_err(|e| e.to_string()));
        match read {
            Ok(Value::Object(m)) => m,
            Ok(_) => Map::new(),
            Err(e) => {
                crate::logging::warn(LOGGER, &format!("設定ファイルを読めませんでした(既定値で続行): {e}"));
                Map::new()
            }
        }
    }

    pub fn get(&self, key: &str) -> Option<Value> {
        self.load_all().get(key).cloned()
    }

    /// Python `str(get(key, "") or "").strip()`
    pub fn get_str(&self, key: &str) -> String {
        self.get(key).map(|v| crate::pyval::strip(&crate::pyval::str_or_empty(&v)).to_string()).unwrap_or_default()
    }

    /// Python `int(get(key, default))`。読めなければ None
    pub fn get_int(&self, key: &str, default: i64) -> Option<i64> {
        match self.get(key) {
            None => Some(default),
            Some(v) => crate::pyval::int_of(&v).and_then(|n| i64::try_from(n).ok()),
        }
    }

    fn write(&self, data: Map<String, Value>) -> std::io::Result<()> {
        if let Some(parent) = self.path.parent() {
            std::fs::create_dir_all(parent)?;
        }
        let tmp = self.path.with_extension("json.tmp");
        std::fs::write(&tmp, to_python_json(&Value::Object(data)))?;
        // ウイルス対策などが掴んでいる間は差し替えられないので、少し待ってやり直す
        let mut tries = 0;
        while let Err(e) = std::fs::rename(&tmp, &self.path) {
            tries += 1;
            if tries >= 10 || e.kind() != std::io::ErrorKind::PermissionDenied {
                let _ = std::fs::remove_file(&tmp);
                return Err(e);
            }
            std::thread::sleep(std::time::Duration::from_millis(50 * tries));
        }
        Ok(())
    }

    /// 書き込めなければ false
    pub fn save(&self, key: &str, value: Value) -> bool {
        let shown = crate::pyval::str_of(&value);
        let _g = LOCK.lock().unwrap_or_else(|e| e.into_inner());
        let mut data = self.load_all();
        data.insert(key.to_string(), value);
        if let Err(e) = self.write(data) {
            crate::logging::warn(LOGGER, &format!("設定ファイルに書けませんでした: {}", crate::logging::os_error_text(&e, &self.path)));
            return false;
        }
        crate::logging::info(LOGGER, &format!("設定を保存しました: {key}={shown}"));
        true
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use serde_json::json;

    #[test]
    fn save_keeps_unknown_keys_and_the_python_format() {
        let d = tempfile::tempdir().unwrap();
        let s = UserSettings::new(d.path().join("sub").join("user_config.json"));
        assert!(s.save("output_dir", json!("\\\\server\\共有")));
        assert!(s.save("step_row_pitch", json!(3)));
        assert_eq!(std::fs::read_to_string(s.path()).unwrap(), "{\n  \"output_dir\": \"\\\\\\\\server\\\\共有\",\n  \"step_row_pitch\": 3\n}");
        assert_eq!((s.get_int("step_row_pitch", 2), s.get_int("無い", 2), s.get_int("output_dir", 2)), (Some(3), Some(2), None));
        assert_eq!(std::fs::read_dir(d.path().join("sub")).unwrap().count(), 1);
    }
}

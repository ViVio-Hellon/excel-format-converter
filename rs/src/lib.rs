//! 作業標準書 書式変換の本体。画面と API・転記エンジン・Excel ブリッジ(cscript → VBScript → Excel)。
//! 窓(Tauri)は `../src-tauri`、待ち受け(Axum)は `app_main` が受け持ち、どちらも同じ `web::router` を通る。

pub mod app_config;
pub mod bridge;
pub mod convert;
pub mod fs_browse;
pub mod jobs;
pub mod log_view;
pub mod logging;
pub mod paths;
pub mod procinfo;
pub mod pyval;
pub mod service;
pub mod settings;
pub mod template_xlsx;
pub mod tenki;
pub mod timing;
pub mod trace;
pub mod user_settings;
pub mod web;

pub mod app_main;
pub mod control;
pub mod desktop;
pub mod idle;
pub mod launch_guard;
pub mod store_migrate;

/// 単体の試験で環境変数(ローカル領域の場所)を差し替える間だけ持つ錠。試験は同じプロセスで並んで走るため
#[cfg(test)]
pub(crate) fn env_lock() -> std::sync::MutexGuard<'static, ()> {
    static LOCK: std::sync::Mutex<()> = std::sync::Mutex::new(());
    LOCK.lock().unwrap_or_else(|e| e.into_inner())
}

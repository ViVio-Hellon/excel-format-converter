//! 起動の流れ(連携契約 v1)。
//!
//! ```text
//! ExcelFormatConverter.exe                          デスクトップ版(窓。ポートを開かない。src-tauri が窓を受け持つ)
//! ExcelFormatConverter.exe --browser                ブラウザ版: 127.0.0.1 のポート 0 で待ち受けてブラウザで開く
//! … --launcher-protocol 1               ランチャー管理下: 標準出力に通知(JSON Lines)。ブラウザも窓も自分で出さない
//! ExcelFormatConverter.exe --status [--text]        状態。0 = 使える / 2 = 準備中 / 1 = 動いていない
//! ExcelFormatConverter.exe --stop [--force]         停止。0 = 止めた / 3 = 処理中・未保存なので止めなかった / 1 = 失敗
//! ```
//!
//! - `--port N` は試験用だけ(決まった番号に戻る道は無い。空いていなければ起動しない)
//! - `--no-browser` はブラウザを開かない(試験・診断用)
//! - デスクトップ版とブラウザ版は、同時起動の錠(runtime\app.lock)で同時に動かない。
//!   0.2.4 まで(Python 版)が動いているときも開かない(設定と作業フォルダを 2 つから書かないため)

use crate::*;
use std::sync::atomic::Ordering;
use std::sync::Arc;

/// ログに書く URL(「?」以降は書かない)。
pub fn url_for_log(url: &str) -> &str {
    url.split('?').next().unwrap_or(url)
}

pub fn open_browser(url: &str) {
    #[cfg(windows)]
    let r = std::process::Command::new("rundll32").args(["url.dll,FileProtocolHandler", url]).spawn();
    #[cfg(not(windows))]
    let r = std::process::Command::new("xdg-open").arg(url).spawn();
    if let Err(e) = r {
        logging::warn("launcher", &format!("ブラウザを開けませんでした: {e}"));
    }
}

/// 起動できない理由を見せる(Windows はメッセージの窓。0.46.6 と同じ)。ランチャー管理下では窓を出さない
pub fn report_failure(message: &str, open: bool) {
    eprintln!("\n[エラー] {message}");
    logging::error("launcher", &format!("起動に失敗: {message}"));
    notice(message, open);
}

/// 窓で知らせる(ランチャー管理下・試験の --no-browser では出さない)
pub fn notice(message: &str, open: bool) {
    if control::launcher() || !open || std::env::var("FORMAT_CONVERTER_QUIET").map(|v| !v.trim().is_empty()).unwrap_or(false) {
        return;
    }
    #[cfg(windows)]
    {
        use windows_sys::Win32::UI::WindowsAndMessaging::{MessageBoxW, MB_ICONWARNING, MB_TOPMOST};
        let w = |s: &str| s.encode_utf16().chain(std::iter::once(0)).collect::<Vec<u16>>();
        unsafe {
            MessageBoxW(std::ptr::null_mut(), w(message).as_ptr(), w("作業標準書 書式変換").as_ptr(), MB_ICONWARNING | MB_TOPMOST);
        }
    }
    let _ = message;
}

/// 標準出力へ 1 行(書けなくても止まらない)
fn say(text: &str) {
    control::out_line(text);
}

/// 入口。`desktop` = 窓を出せる exe(src-tauri)から呼んだか。窓は呼んだ側が開くので、ここでは
/// デスクトップ版のときは `None` を返して呼んだ側に任せる。
pub fn cli(args: &[String], desktop: bool) -> i32 {
    let has = |f: &str| args.iter().any(|a| a == f);
    control::set_launcher(control::launcher_arg(args));
    if has("--version") {
        let c = app_config::AppConfig::load();
        say(&format!("{} {}", c.display_name(), c.version()));
        return 0;
    }
    if has("--status") {
        let (line, code) = control::status(has("--text"));
        say(&line);
        return code;
    }
    if has("--stop") {
        let (line, code) = control::stop(has("--force"));
        say(&line);
        return code;
    }
    if has("--check") {
        let (text, code) = environment_check();
        say(&text);
        return code;
    }
    if desktop && !has("--browser") {
        // 窓は呼んだ側(src-tauri)が開く
        return -1;
    }
    let port = args.iter().position(|a| a == "--port").and_then(|i| args.get(i + 1)).and_then(|p| p.parse::<u16>().ok());
    let open = !has("--no-browser") && !control::launcher();
    let rt = tokio::runtime::Builder::new_multi_thread().enable_all().build().expect("tokio");
    rt.block_on(run_browser(port, open, !has("--no-browser")))
}

/// start.bat --check: 環境の確認だけして終わる(診断用)。0 = 問題なし / 1 = 作業用フォルダに書けない
fn environment_check() -> (String, i32) {
    let conf = app_config::AppConfig::load();
    conf.ensure_local_dirs();
    let root = conf.local_root();
    let probe = conf.local_dir("runtime").join(".write-test");
    let written = std::fs::write(&probe, "ok").and_then(|_| std::fs::remove_file(&probe));
    let head = match &written {
        Ok(()) => "実行環境の確認: 問題ありません".to_string(),
        Err(e) => format!("実行環境の確認: 作業用フォルダに書き込めません: {}", logging::os_error_text(e, &probe)),
    };
    let app = app_config::app_root();
    let mut lines = vec![
        head,
        String::new(),
        format!("アプリID      : {}", conf.app_id()),
        format!("表示名        : {}", conf.display_name()),
        format!("バージョン    : {}", conf.version()),
        format!("設定ファイル  : {}", app.join("config").join("app.json").display()),
        format!("アプリ本体    : {}", app.display()),
        format!("ローカル領域  : {}", root.display()),
        "ポート        : 固定しません(ブラウザ版だけが 127.0.0.1 の空きポートを使います)".to_string(),
        format!("cscript.exe   : {}", crate::bridge::cscript_path().map(|p| p.display().to_string()).unwrap_or_else(|e| e.message)),
    ];
    if !conf.load_error.is_empty() {
        lines.push(format!("注意          : {}", conf.load_error));
    }
    (lines.join("\n"), if written.is_ok() { 0 } else { 1 })
}

/// 記録の準備: 古い記録を消し、起動を 1 行残す。
pub fn start_records(state: &web::AppState, log_state: &logging::ApplyState, mode: &str) {
    trace::set_version(&state.conf.version());
    let keep = settings::log_keep_days(&state.settings);
    let gone = trace::cleanup(keep);
    trace::event(
        "app.start",
        &format!("起動しました(版 {})", state.conf.version()),
        if log_state.problem.is_empty() { "INFO" } else { "WARN" },
        Some(serde_json::json!({"app_root": app_config::app_root().display().to_string(), "log_dir": log_state.dir,
            "log_dir_problem": log_state.problem, "removed_old_logs": gone, "runtime": "rust", "mode": "main",
            "ui": mode, "launcher": control::launcher()})),
        &[],
    );
}

/// 両方のモードで同じ下ごしらえ(設定・ログ・いまいるフォルダ)。
pub struct Base {
    pub conf: app_config::AppConfig,
    pub settings: user_settings::UserSettings,
    pub log_state: logging::ApplyState,
}

pub fn prepare(mode: &str) -> Base {
    let conf = app_config::AppConfig::load();
    conf.ensure_local_dirs();
    logging::init(conf.local_dir("logs"));
    // いまいるフォルダをアプリの外(ローカル領域の work)へ移す(Windows は
    // どれかのプロセスがいるフォルダを消せないので、起こした子が残っていても版を入れ替えられるように)
    let work = conf.local_dir("work");
    if let Err(e) = std::fs::create_dir_all(&work).and_then(|_| std::env::set_current_dir(&work)) {
        logging::warn("launcher", &format!("いまいるフォルダをアプリの外へ移せませんでした(続けます): {}", e));
    }
    logging::info("launcher", &"=".repeat(60));
    logging::info("launcher", &format!("起動: mode=main ui={mode} pid={} launcher={}", std::process::id(), control::launcher()));
    logging::info("launcher", &format!("実行ファイル: {}", std::env::current_exe().map(|p| p.display().to_string()).unwrap_or_default()));
    logging::info("launcher", &format!("アプリ本体: {}", app_config::app_root().display()));
    logging::info("launcher", &format!("ローカル領域: {}", conf.local_root().display()));
    if !conf.load_error.is_empty() {
        logging::warn("app_config", &conf.load_error);
    }
    if let Some((from, n)) = store_migrate::run(&conf) {
        logging::info("launcher", &format!("Store 版の Python が使っていた場所のデータを写しました(元は残しています): {} から {n} 個", from.display()));
    }
    let settings = user_settings::UserSettings::new(conf.user_config_path());
    let log_state = logging::apply_settings(&settings.get_str("log_dir"), &app_config::app_root());
    if !log_state.problem.is_empty() {
        logging::warn("logging_utils", &format!("記録の置き場所に書けません: {}", log_state.problem));
    }
    Base { conf, settings, log_state }
}

/// 同時起動の錠が取れなかった: どう答えるか(連携契約 v1 §3)
pub enum Other {
    /// 同じモードで動いている(2つ目は reused を出して 0 で終わる)
    Same(control::Seen),
    /// 別のモードが動いている
    Different(String),
}

pub fn classify_other(mode: &str, refused: &str) -> Other {
    let s = control::wait_ready(std::time::Duration::from_secs(30));
    match s.mode.as_deref() {
        Some(m) if m == mode && s.pid.is_some() && s.state != "starting" && s.state != "stopped" => Other::Same(s),
        _ => Other::Different(refused.to_string()),
    }
}

/// 0.2.4 まで(Python 版)が動いていれば、開かない理由
pub fn old_version_running(guard: &launch_guard::Guard) -> Option<String> {
    let old = guard.old_version()?;
    Some(format!("作業標準書 書式変換の前の版(Python 版・pid {})が動いています。同時には使えないので、開くのをやめました。\n前の版の画面の「終了」か、stop.bat で止めてから、もう一度開いてください。", old.pid))
}

/// 同じモードでもう動いている: 動いている方の ready(reused)を出す
pub fn emit_reused(mode: &str, s: &control::Seen) {
    let mut extra = serde_json::json!({"reused": true});
    if mode == "browser" {
        extra["url"] = serde_json::json!(s.url);
    }
    control::emit("ready", mode, s.pid.unwrap_or(0), extra);
}

/// 起動時の確かめをログに残す(原紙・cscript・Excel・出力フォルダ)。両方のモードで同じ
pub fn initialize(state: &web::AppState) {
    for (label, ok, detail) in settings::startup_checks(state) {
        let line = format!("{label}: {} {detail}", if ok { "OK" } else { "要確認" });
        if ok { logging::info("launcher", &line) } else { logging::warn("launcher", &line) }
    }
}

/// 終わるときの片付け(両方のモードで同じ)
pub fn tidy() {
    // 転記の途中で終わるとき: Excel ブリッジに中断を伝え、Excel を閉じるのを少し待つ(見えない Excel を残さない)
    if jobs::request_cancel(convert::JOB_KIND).is_some() {
        let end = std::time::Instant::now() + std::time::Duration::from_secs(8);
        while jobs::running().is_some() && std::time::Instant::now() < end {
            std::thread::sleep(std::time::Duration::from_millis(100));
        }
    }
    control::finish();
}

async fn run_browser(port: Option<u16>, open: bool, show: bool) -> i32 {
    let base = prepare("browser");
    let conf = base.conf.clone();
    let guard = launch_guard::Guard::new(conf.clone());

    // --- 同時起動の錠(デスクトップ版とも同じ錠) ---
    let _app_lock = match guard.hold_app_lock("browser") {
        Ok(f) => f,
        Err(msg) => {
            return match tokio::task::block_in_place(|| classify_other("browser", &msg)) {
                Other::Same(s) => {
                    logging::info("launcher", &format!("既存のインスタンスに合流します: {}", url_for_log(&s.url)));
                    if control::launcher() {
                        emit_reused("browser", &s);
                    } else {
                        say(&format!("すでに起動しています。ブラウザを開きます: {}", s.url));
                        if open {
                            open_browser(&s.url);
                        }
                    }
                    0
                }
                Other::Different(text) => {
                    logging::warn("launcher", &format!("起動しません: {text}"));
                    control::emit_error("browser", "already_running_other_mode", &text);
                    report_failure(&text, show);
                    2
                }
            };
        }
    };
    control::begin("browser");

    if let Some(text) = tokio::task::block_in_place(|| old_version_running(&guard)) {
        control::emit_error("browser", "already_running_other_mode", &text);
        report_failure(&text, show);
        control::finish();
        return 2;
    }

    // --- 127.0.0.1 のポート 0(OS が割り当てる)。そのリスナーをそのままサーバへ渡す ---
    let listener = match tokio::net::TcpListener::bind(("127.0.0.1", port.unwrap_or(0))).await {
        Ok(l) => l,
        Err(e) => {
            let text = format!("サーバを起動できませんでした: {e}");
            control::emit_error("browser", "bind_failed", &text);
            report_failure(&text, show);
            control::finish();
            return 1;
        }
    };
    let port = listener.local_addr().map(|a| a.port()).unwrap_or(0);

    let token = web::new_token();
    let notify = Arc::new(tokio::sync::Notify::new());
    let state = web::build_state(conf.clone(), token.clone(), port, base.settings, notify.clone());
    start_records(&state, &base.log_state, "browser");
    let app = web::router(state.clone());
    // 入口だけ(合言葉は付けない。画面に埋め込んである)
    let url = format!("http://127.0.0.1:{port}/");
    logging::info("server", &format!("待ち受け開始: {} (mode=main)", url_for_log(&url)));
    guard.write_lock(port, &token);

    initialize(&state);
    // 画面が居なくなったら終わる(停止は /api/shutdown と同じ道。処理中・未保存のあいだは落とさない)
    {
        let n = notify.clone();
        idle::install(Box::new(move || {
            n.notify_waiters();
            n.notify_one();
        }), Box::new(control::busy));
    }
    {
        let n = notify.clone();
        control::set_exit_hook(move || {
            n.notify_waiters();
            n.notify_one();
        });
    }
    state.ready.store(true, Ordering::SeqCst);
    *state.stage.lock().unwrap() = ("起動完了".into(), "done".into());
    logging::info("server", "準備状態: ready=True stage=起動完了");
    control::ready_browser(&url);

    if open {
        logging::info("launcher", &format!("ブラウザを開きます: {}", url_for_log(&url)));
        open_browser(&url);
    } else if !control::launcher() {
        say(&format!("起動しました: {url}"));
    }

    let stop = notify.clone();
    let served = axum::serve(listener, app)
        .with_graceful_shutdown(async move {
            tokio::select! {
                _ = stop.notified() => {},
                _ = tokio::signal::ctrl_c() => {},
            }
        })
        .await;
    tokio::task::block_in_place(tidy);
    guard.release_own_lock();
    match served {
        Ok(()) => {
            logging::info("launcher", "終了しました: mode=main");
            0
        }
        Err(e) => {
            logging::error("launcher", &format!("サーバが止まりました: {e}"));
            1
        }
    }
}

#[cfg(test)]
mod url_tests {
    #[test]
    fn token_is_not_logged() {
        assert_eq!(super::url_for_log("http://127.0.0.1:5000/?t=abc"), "http://127.0.0.1:5000/");
        assert_eq!(super::url_for_log("http://127.0.0.1:5000/"), "http://127.0.0.1:5000/");
    }
}

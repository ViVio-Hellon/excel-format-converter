//! 「中断」を伝えても終わらない cscript は、待ってから止める(見えない所で動き続けない)。
#![cfg(unix)]

use format_converter::{app_config::AppConfig, bridge, timing::Timings};
use std::os::unix::fs::PermissionsExt;
use std::sync::atomic::AtomicBool;

#[test]
fn a_script_that_ignores_cancel_is_killed() {
    let tmp = tempfile::tempdir().unwrap();
    let (fake, pid, book) = (tmp.path().join("cscript"), tmp.path().join("pid"), tmp.path().join("b.xls"));
    std::fs::write(&fake, format!("#!/bin/sh\necho $$ > {}\nprintf 'step\\tstart read\\t1.0\\r\\n'\nexec sleep 300\n", pid.display())).unwrap();
    std::fs::set_permissions(&fake, std::fs::Permissions::from_mode(0o755)).unwrap();
    std::fs::write(&book, "x").unwrap();
    std::env::set_var("FORMAT_CONVERTER_LOCAL_DIR", tmp.path().join("local"));
    std::env::set_var("PATH", format!("{}:{}", tmp.path().display(), std::env::var("PATH").unwrap()));
    let watch = bridge::Watch { on_step: &|_| {}, cancel: &AtomicBool::new(true) };
    let conf = AppConfig::load();
    conf.ensure_local_dirs();
    let e = bridge::read_book(&conf, &book, &watch, &mut Timings::default()).unwrap_err();
    assert!(e.cancelled && e.message.contains("中断しました"), "{}", e.message);
    let pid: u32 = std::fs::read_to_string(&pid).unwrap().trim().parse().unwrap();
    assert!(!format_converter::procinfo::is_alive(pid));
}

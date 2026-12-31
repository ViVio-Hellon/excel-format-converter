//! 記録(ログ)の置き場所・名前・読み方・片付けの決まり。共有フォルダの代わりは一時フォルダ。
//! 記録の置き場所はプロセスで 1 つなので、1 つの試験で順に確かめる。

use format_converter::{logging, trace};
use std::path::{Path, PathBuf};

const TOOL: &str = "formatconverter";

fn names(d: &Path) -> Vec<String> {
    let mut v: Vec<String> = std::fs::read_dir(d).unwrap().flatten().map(|e| e.file_name().to_string_lossy().into_owned()).collect();
    v.sort();
    v
}

#[test]
fn places_names_reading_and_cleanup() {
    let tmp = tempfile::tempdir().unwrap();
    let (local, shared) = (tmp.path().join("local"), tmp.path().join("共有ログ"));
    std::fs::create_dir_all(&shared).unwrap();
    logging::init(local.clone());
    let pc = trace::pc_name();
    let today = chrono::Local::now().format("%Y%m%d").to_string();
    let old = (chrono::Local::now() - chrono::Duration::days(400)).format("%Y%m%d").to_string();
    let rids = || trace::read(7, true, 1000).iter().filter_map(|r| r.get("rid").and_then(|v| v.as_str()).map(String::from)).collect::<Vec<_>>();

    // 出力パスの直下には置かず、ツールの名前のフォルダへ
    let st = logging::apply_settings(&shared.display().to_string(), tmp.path());
    assert_eq!((PathBuf::from(&st.dir), st.problem.as_str()), (shared.join(TOOL), ""));
    trace::event("test.where", "置き場所の試験", "INFO", None, &[]);
    logging::warn("test", "置き場所の試験");
    assert_eq!(names(&shared), [TOOL]);
    let mut want = [format!("{TOOL}_記録_{pc}_{today}.jsonl"), format!("{TOOL}_{pc}_{today}.log")];
    want.sort();
    assert_eq!(names(&shared.join(TOOL)), want);
    let text = std::fs::read_to_string(trace::file_for_today()).unwrap();
    let rec: serde_json::Value = serde_json::from_str(text.lines().last().unwrap()).unwrap();
    assert_eq!(rec["tool"], TOOL);

    // 前の版の記録も読む(書かない・動かさない)。ほかのツールの行は読まない
    let row = |rid: &str, ver: &str, ev: &str| format!("{{\"t\": \"{}\", \"lv\": \"ERROR\", \"ev\": \"{ev}\", \"rid\": \"{rid}\", \"ver\": \"{ver}\", \"pc\": \"{pc}\"}}\n", chrono::Local::now().format("%Y-%m-%dT%H:%M:%S.000"));
    let old_name = shared.join(format!("記録_{pc}_{today}.jsonl"));
    std::fs::write(&old_name, row("aaaa1111", "0.1.4", "job.failed") + &row("dbv22222", "0.32.0", "save.failed")).unwrap();
    let old_dir = shared.join("ExcelFormatConverter");
    std::fs::create_dir_all(&old_dir).unwrap();
    std::fs::write(old_dir.join(format!("ExcelFormatConverter_記録_{pc}_{today}.jsonl")), row("bbbb3333", "0.2.1", "job.failed")).unwrap();
    trace::event("test.new", "新しい記録", "ERROR", None, &[("rid", "cccc4444".into())]);
    let got = rids();
    for r in ["aaaa1111", "bbbb3333", "cccc4444"] {
        assert!(got.iter().any(|x| x == r), "{r} が読めない: {got:?}");
    }
    assert!(!got.iter().any(|x| x == "dbv22222"), "ほかのツールの行を読んだ");
    assert!(!std::fs::read_to_string(&old_name).unwrap().contains("cccc4444"));

    // 片付け: この PC の、このツールの、古い記録だけ
    let t = shared.join(TOOL);
    let mine = [
        t.join(format!("{TOOL}_記録_{pc}_{old}.jsonl")),
        t.join(format!("{TOOL}_{pc}_{old}.log")),
        old_dir.join(format!("ExcelFormatConverter_記録_{pc}_{old}.jsonl")),
        old_dir.join(format!("ExcelFormatConverter_{pc}_{old}.log")),
        shared.join(format!("format_converter_{pc}_{old}.log")),
    ];
    let keep = [
        shared.join(format!("記録_{pc}_{old}.jsonl")), // ほかのツールと共有だった
        t.join(format!("{TOOL}_記録_ほかのPC_{old}.jsonl")),
        shared.join("dbviewer").join(format!("dbviewer_{pc}_{old}.log")),
        shared.join("nippou").join(format!("nippou_動作記録_{pc}.log")),
        shared.join(format!("dbviewer_{pc}_{old}.log")),
    ];
    for p in mine.iter().chain(&keep) {
        std::fs::create_dir_all(p.parent().unwrap()).unwrap();
        std::fs::write(p, "x").unwrap();
    }
    assert_eq!(trace::cleanup(30), mine.len());
    assert!(mine.iter().all(|p| !p.exists()) && keep.iter().all(|p| p.exists()) && trace::file_for_today().exists());

    // 届かない場所なら、この PC の中へ(止まらない)
    std::fs::write(tmp.path().join("ファイル"), "x").unwrap();
    let st = logging::apply_settings(&tmp.path().join("ファイル").join("下").display().to_string(), tmp.path());
    assert!(!st.problem.is_empty());
    assert_eq!(PathBuf::from(&st.dir), local.join(TOOL));
    trace::event("test.fallback", "ローカルへ", "INFO", None, &[]);
    assert!(trace::file_for_today().starts_with(&local) && trace::file_for_today().is_file());
}

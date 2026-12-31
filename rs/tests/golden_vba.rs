//! 照合: 旧書式の配置計画が、VBA の実出力(転記結果・転記ログ)と一致するか。Excel は使わない。
//!
//! `Options::vba()`(意図した差異を切った状態)で、値・書体・結合・印刷範囲・改ページ・転記ログの
//! すべてが VBA 実出力と同じであることを確かめる。

mod common;

use common::*;
use format_converter::tenki::placer::Op;
use format_converter::tenki::rules::Options;
use serde_json::{json, Value};
use std::collections::{BTreeMap, BTreeSet};

/// VBA と完全に同じになること
#[test]
fn four_books_match_the_vba_output() {
    for (code, pages) in CODES.iter().zip([3, 2, 3, 2]) {
        let plan = plan(code, Options::vba());
        let sheet = Replay::of(&plan);
        let (want, e) = expected(code);
        let got = sheet.looks();
        assert!(!want.values.is_empty() && !want.fonts.is_empty() && !want.merges.is_empty(), "見本が空");
        assert_eq!(got.values, want.values, "{code}: 値");
        assert_eq!(got.fonts, want.fonts, "{code}: 書体");
        assert_eq!(got.merges, want.merges, "{code}: 結合");
        assert_eq!((got.print_area, got.breaks), (want.print_area, want.breaks), "{code}: 印刷範囲・改ページ");
        assert_eq!(log_rows(&plan), e["log"], "{code}: 転記ログ");
        assert_eq!((plan.new_pages, json!(sheet.max_row)), (pages, e["max_row"].clone()), "{code}: ページ数");
    }
}

/// 承認済みの直し(D2 印刷範囲・ページ番号、D5 システム行)だけが VBA と違うこと
#[test]
fn only_the_approved_fixes_differ_from_vba() {
    for (code, last) in CODES.iter().zip([75, 52, 75, 52]) {
        let plan = plan(code, Options::default());
        let got = Replay::of(&plan).looks();
        let (want, e) = expected(code);
        assert_eq!(got.print_area, format!("$B$1:$Q${last}"), "{code}");
        let keys: BTreeSet<&String> = got.values.keys().chain(want.values.keys()).collect();
        let differ: Vec<&&String> = keys.iter().filter(|k| got.values.get(**k) != want.values.get(**k)).collect();
        assert!(differ.iter().all(|k| ["M2", "M30", "M53", "M76"].contains(&k.as_str())), "{code}: {differ:?}");
        let rows = log_rows(&plan);
        let (system, rest): (Vec<Value>, Vec<Value>) = rows.as_array().unwrap().iter().cloned().partition(|r| r[1] == "(システム)");
        assert_eq!(json!(rest), e["log"], "{code}");
        if *code == "7-1-2" {
            assert_eq!([&got.values["M2"], &got.values["M30"], &got.values["M53"]], ["全            3ページ中1", "全            3ページ中2", "全            3ページ中3"]);
            assert_eq!(system.iter().map(|r| r[2].as_str().unwrap()).collect::<Vec<_>>(), ["2枚目を自動追加", "3枚目を自動追加"]);
        }
    }
}

/// VBA 実出力がまだ無い旧書式 3 冊。照合先は、VBA の手順を写した独立の試算
/// (試算のほうは、上の 4 冊で VBA 実出力と一致を確かめてある)
#[test]
fn three_more_books_match_the_simulated_vba() {
    for code in ["9-1-1-3", "9-5", "切断機点検"] {
        let want = load(&format!("predicted/{code}.json"));
        let p = plan(code, Options::vba());
        let writes: BTreeMap<String, Value> = p
            .ops
            .iter()
            .filter_map(|op| match op {
                Op::Write { cell, value, .. } => Some((cell.clone(), value_json(value))),
                _ => None,
            })
            .collect();
        let want_writes: BTreeMap<String, Value> = want["writes"].as_object().unwrap().iter().map(|(k, v)| (k.clone(), num(v))).collect();
        assert_eq!(writes, want_writes, "{code}");
        assert_eq!(log_rows(&p), want["log"], "{code}");
        assert_eq!(json!(p.new_pages), want["new_pages"], "{code}");
        let d = plan(code, Options::default());
        assert_eq!(Replay::of(&d).looks().print_area, format!("$B$1:$Q${}", 29 + 23 * (d.new_pages - 1)), "{code}");
    }
}

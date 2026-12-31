//! 1冊の書式変換を通しで行う(VBA Main_Transfer の全体)。
//!
//! 読む(Excel) → 判定して配置計画を作る → 原紙のコピーに当てて保存(Excel)。
//! 長い処理(`jobs`)から呼ばれ、進捗を `progress(pct, message)` で伝える。
//! 段ごとの時間を測り(`timing`)、結果と `転記時間.csv` に残す。「中断」は `cancel` で受け取る。

use crate::app_config::AppConfig;
use crate::bridge::{self, ApplyResult, BridgeError, Watch};
use crate::jobs::{Failure, Outcome, Progress};
use crate::logging;
use crate::pyval::{name_of, round_to};
use crate::tenki::placer::{plan_transfer, Op, Plan};
use crate::tenki::rules::{Options, SHEET_TPL};
use crate::timing::{self, seconds_text, Timings};
use serde_json::{json, Value};
use std::collections::HashMap;
use std::path::{Path, PathBuf};
use std::sync::atomic::{AtomicBool, AtomicUsize, Ordering};

const LOGGER: &str = "service";
/// 出力ファイル名(D6): 転記結果_<旧ブック名>_yyyymmdd_hhmmss.xlsx
pub const OUTPUT_PREFIX: &str = "転記結果_";
pub const OUTPUT_SUFFIX: &str = ".xlsx";
/// ファイル名に使えない文字
pub const BAD_NAME: [char; 9] = ['\\', '/', ':', '*', '?', '"', '<', '>', '|'];

/// 使えない文字を「_」に
pub fn safe_name(text: &str) -> String {
    text.replace(BAD_NAME, "_")
}

/// 転記結果のファイルの場所。同名があれば _2, _3 …(VBA のシート名と同じ付け方)
pub fn output_path(source: &Path, out_dir: &Path, stamp: &str) -> PathBuf {
    let name = name_of(source);
    let stem = safe_name(name.strip_suffix(crate::pyval::suffix_of(&name)).unwrap_or(&name));
    let base = format!("{OUTPUT_PREFIX}{stem}_{stamp}");
    let mut path = out_dir.join(format!("{base}{OUTPUT_SUFFIX}"));
    let mut n = 1;
    while path.exists() {
        n += 1;
        path = out_dir.join(format!("{base}_{n}{OUTPUT_SUFFIX}"));
    }
    path
}

/// Excel 側で決まった図形の結果 → 転記ログの文言
fn shape_texts(plan: &Plan, states: &HashMap<i64, String>) -> HashMap<i64, String> {
    let mut out = HashMap::new();
    for op in &plan.ops {
        let Op::Log { event, copy_fail, paste_fail } = op else { continue };
        let Some(r) = event.shape_ref else { continue };
        match states.get(&r).map(String::as_str) {
            Some("copy") => out.insert(r, copy_fail.clone()),
            Some("paste") => out.insert(r, paste_fail.clone()),
            _ => None,
        };
    }
    out
}

/// 「read sheet 2/7」「plan 300/1200」の 2 と 7
fn fraction(step: &str) -> (i64, i64) {
    let parsed = step.rsplit_once(' ').and_then(|(_, f)| f.split_once('/')).and_then(|(i, n)| Some((i.parse().ok()?, n.parse::<i64>().ok()?)));
    parsed.map(|(i, n)| (i, n.max(1))).unwrap_or((0, 1))
}

/// bridge.vbs read の段 → 進み具合(5〜35%)。文言が変わるたびに画面の段が1つ増え、時間が付く
fn read_step(progress: Progress, step: &str) {
    if step == "start excel" {
        progress(5, "Excel を起動しています(読み取り)");
    } else if step.starts_with("open ") {
        progress(8, "旧書式ブックを開いています");
    } else if step.starts_with("read sheet ") || step.starts_with("skip sheet ") {
        let (i, n) = fraction(step);
        let what = if step.starts_with("read") { "を読み取っています" } else { "は使わないので飛ばしています" };
        progress(10 + 25 * (i - 1) / n, &format!("シート {i}/{n} {what}"));
    } else if step == "stop excel" {
        progress(35, "Excel を閉じています(読み取り)");
    }
}

/// bridge.vbs apply の段 → 進み具合(60〜95%)
fn apply_step(progress: Progress, opens: &AtomicUsize, step: &str) {
    if step == "start excel" {
        progress(60, "Excel を起動しています(書き込み)");
    } else if step.starts_with("open ") {
        let first = opens.fetch_add(1, Ordering::SeqCst) == 0;
        progress(62, if first { "原紙を開いています" } else { "旧書式ブックを開いています(写真・図)" });
    } else if step == "copy template" {
        progress(64, "原紙の写しを作っています");
    } else if step == "run plan" {
        progress(65, "新書式へ書き込んでいます");
    } else if step.starts_with("plan ") {
        let (i, n) = fraction(step);
        progress(65 + 25 * i / n, "新書式へ書き込んでいます");
    } else if step.starts_with("save ") {
        progress(92, "保存しています");
    } else if step == "stop excel" {
        progress(95, "Excel を閉じています(書き込み)");
    }
}

fn check_cancel(cancel: &AtomicBool, place: &str) -> Result<(), Failure> {
    if cancel.load(Ordering::SeqCst) {
        return Err(Failure { kind: "JobCancelled", message: format!("中断しました({place})。"), cancelled: true });
    }
    Ok(())
}

impl From<BridgeError> for Failure {
    fn from(e: BridgeError) -> Failure {
        Failure { kind: "BridgeError", message: e.message, cancelled: e.cancelled }
    }
}

pub struct Request {
    pub source: PathBuf,
    pub template: PathBuf,
    pub out_dir: PathBuf,
    pub options: Options,
}

/// 途中まで分かったこと(失敗・中断でも時間の記録に使う)
#[derive(Default)]
struct Seen {
    plan: Option<Plan>,
    applied: Option<ApplyResult>,
}

impl Seen {
    fn shapes(&self, ok: bool) -> usize {
        self.applied.iter().flat_map(|a| a.shapes.values()).filter(|v| (*v == "ok") == ok).count()
    }

    /// 時間を CSV に1行と、ログに1行
    fn record(&self, conf: &AppConfig, timings: &mut Timings, outcome: &str, source: &Path) -> Option<PathBuf> {
        timings.stop();
        let name = name_of(source);
        let row = timing::Outcome {
            outcome,
            source: &name,
            old_pages: self.plan.as_ref().map_or(0, |p| p.pages.len()),
            new_pages: self.plan.as_ref().map_or(0, |p| p.new_pages),
            shapes: self.shapes(true),
            version: &conf.version(),
        };
        let path = timing::write_csv(&logging::current_dir(), timings, &row);
        let cols: Vec<String> = timing::COLUMNS.iter().map(|c| (c.1, timings.column_sec(c.0))).filter(|c| c.1 > 0.0).map(|(label, sec)| format!("{label}={sec:.1}")).collect();
        logging::info(LOGGER, &format!("時間: {outcome} {name} 合計 {:.1}秒 / {}", timings.total_sec(), cols.join(" ")));
        path
    }
}

pub fn convert(conf: &AppConfig, req: &Request, progress: Progress, cancel: &AtomicBool) -> Result<Outcome, Failure> {
    let mut timings = Timings::default();
    let mut seen = Seen::default();
    let done = steps(conf, req, progress, cancel, &mut timings, &mut seen);
    let out = match done {
        Ok(out) => out,
        Err(e) => {
            seen.record(conf, &mut timings, if e.cancelled { "中断" } else { "失敗" }, &req.source);
            return Err(e);
        }
    };
    let csv = seen.record(conf, &mut timings, "成功", &req.source);
    let (Some(plan), Some(applied)) = (&seen.plan, &seen.applied) else { unreachable!("成功したら両方ある") };
    let result = json!({
        "ok": true, "source": req.source.display().to_string(), "output": out.display().to_string(),
        "old_pages": plan.pages.len(), "new_pages": plan.new_pages, "details_written": plan.details_written,
        "log_rows": plan.log.rows(&shape_texts(plan, &applied.shapes)),
        "shapes_ok": seen.shapes(true), "shapes_failed": seen.shapes(false), "message": "",
        "total_sec": round_to(timings.total_sec(), 1), "timings": timings.to_list(),
        "timing_csv": csv.map(|p| p.display().to_string()).unwrap_or_default(),
    });
    save_result(conf, &result);
    progress(100, "終わりました");
    Ok(Outcome { summary: summary(&result), ok: true })
}

fn steps(conf: &AppConfig, req: &Request, progress: Progress, cancel: &AtomicBool, timings: &mut Timings, seen: &mut Seen) -> Result<PathBuf, Failure> {
    check_cancel(cancel, "読み取りの前")?;
    progress(2, "旧書式ブックを読み取ります(Excel)");
    let on_step = |s: &str| read_step(progress, s);
    let book = bridge::read_book(conf, &req.source, &Watch { on_step: &on_step, cancel }, timings)?;
    check_cancel(cancel, "読み取りのあと")?;
    progress(36, "原紙を確かめています");
    let tpl = timings.measure("template", || crate::template_xlsx::read_template(&req.template, SHEET_TPL))?;
    progress(45, "転記先を決めています");
    let today = chrono::Local::now();
    let plan = timings
        .measure("plan", || plan_transfer(&book, &tpl, req.options.clone(), today.date_naive()))
        .map_err(|message| Failure { kind: "TransferError", message, cancelled: false })?;
    for line in &plan.debug {
        logging::debug(LOGGER, line);
    }
    logging::info(LOGGER, &format!("配置計画: 旧書式 {} ページ → 新書式 {} ページ / 操作 {}", plan.pages.len(), plan.new_pages, plan.ops.len()));
    let out = output_path(&req.source, &req.out_dir, &chrono::Local::now().format("%Y%m%d_%H%M%S").to_string());
    let plan = seen.plan.insert(plan);
    check_cancel(cancel, "書き込みの前")?;
    progress(58, "新書式へ書き込みます(Excel)");
    let old = (req.options.do_photo || req.options.do_shape).then_some(req.source.as_path());
    let opens = AtomicUsize::new(0);
    let on_step = |s: &str| apply_step(progress, &opens, s);
    let applied = bridge::apply_plan(conf, plan, &req.template, old, &out, &Watch { on_step: &on_step, cancel }, timings)?;
    for (r, e) in &applied.shape_errors {
        logging::warn(LOGGER, &format!("[図形複製][警告] ref={r} {e}"));
    }
    for w in &applied.warnings {
        logging::warn(LOGGER, &format!("[Excel][警告] 転記は続けました: {w}"));
    }
    progress(97, "転記ログをまとめています");
    let out = applied.saved.clone().unwrap_or(out);
    seen.applied = Some(applied);
    Ok(out)
}

/// 長い処理の一覧に出す1行(VBA の完了 MsgBox と同じ中身 + かかった時間)
pub fn summary(r: &Value) -> String {
    let n = |k: &str| r[k].as_i64().unwrap_or(0);
    if r["ok"] != json!(true) {
        return r["message"].as_str().unwrap_or("").into();
    }
    let mut text = format!("旧書式 {}ページ → 新書式 {}ページ / 明細 {}件", n("old_pages"), n("new_pages"), n("details_written"));
    if n("shapes_ok") > 0 || n("shapes_failed") > 0 {
        text += &format!(" / 写真・図 {}個", n("shapes_ok"));
        if n("shapes_failed") > 0 {
            text += &format!("(失敗 {})", n("shapes_failed"));
        }
    }
    if r["timings"].as_array().is_some_and(|t| !t.is_empty()) {
        text += &format!(" / {}", seconds_text(r["total_sec"].as_f64().unwrap_or(0.0)));
    }
    text + &format!(" / {}", name_of(Path::new(r["output"].as_str().unwrap_or(""))))
}

// ------------------------------------------------------------------ 結果の控え(画面に出す)
fn result_path(conf: &AppConfig) -> PathBuf {
    conf.work_dir().join("last_result.json")
}

fn save_result(conf: &AppConfig, result: &Value) {
    let path = result_path(conf);
    let done = std::fs::create_dir_all(conf.work_dir()).and_then(|_| std::fs::write(&path, crate::trace::py_json(result)));
    if let Err(e) = done {
        logging::warn(LOGGER, &format!("結果の控えを書けませんでした: {}", logging::os_error_text(&e, &path)));
    }
}

pub fn load_result(conf: &AppConfig) -> Value {
    std::fs::read_to_string(result_path(conf)).ok().and_then(|t| serde_json::from_str(&t).ok()).unwrap_or(Value::Null)
}

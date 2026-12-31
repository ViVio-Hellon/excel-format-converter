//! bridge.vbs の起動と、受け渡しファイルの読み書き。
//!
//! - `read_book`      旧書式ブック → 格子(`tenki::model::Book`)。Excel を使う
//! - `plan_lines`     配置計画 → bridge.vbs が読む TSV の行
//! - `apply_plan`     原紙のコピーに配置計画を当てて .xlsx を保存。Excel を使う

use crate::app_config::AppConfig;
use crate::logging;
use crate::paths::py_resolve;
use crate::pyval::{parse_float, py_float, strip};
use crate::tenki::logbook::HEADER;
use crate::tenki::model::{Book, Cell, Shape, Sheet};
use crate::tenki::placer::{CellValue, Font, Op, Plan};
use crate::tenki::rules;
use crate::timing::{bridge_rows, Timings};
use std::collections::HashMap;
use std::io::{BufRead, BufReader, Read};
use std::path::{Path, PathBuf};
use std::process::{Command, Stdio};
use std::sync::atomic::{AtomicBool, Ordering};
use std::sync::{Arc, Mutex};
use std::time::{Duration, Instant};

const LOGGER: &str = "excel_bridge";
/// Excel ブリッジ(cscript)を待つ上限。旧書式1冊は数秒〜数十秒
const TIMEOUT: Duration = Duration::from_secs(600);
/// 中断を頼んでから、bridge.vbs が自分で Excel を閉じて終わるのを待つ時間。過ぎたら止める
const CANCEL_GRACE: Duration = Duration::from_secs(20);
const EXIT_CANCELLED: i32 = 10;

/// cscript / Excel が動かなかった。文言はそのまま画面に出す
#[derive(Debug)]
pub struct BridgeError {
    pub message: String,
    /// 「中断」で止めた
    pub cancelled: bool,
    /// 失敗・中断でも、そこまでに通った段(時間の測定に使う)
    pub run: Option<RunOutput>,
}

impl BridgeError {
    pub fn new(message: impl Into<String>) -> BridgeError {
        BridgeError { message: message.into(), cancelled: false, run: None }
    }
}

/// 進み具合の受け取り(bridge.vbs の段)と、中断の合図
pub struct Watch<'a> {
    pub on_step: &'a (dyn Fn(&str) + Sync),
    pub cancel: &'a AtomicBool,
}

// ------------------------------------------------------------------ cscript
/// `cscript.exe` の場所。Windows 以外では見つからない
pub fn cscript_path() -> Result<PathBuf, BridgeError> {
    let names: &[&str] = if cfg!(windows) { &["cscript.exe"] } else { &["cscript", "cscript.exe"] };
    let dirs: Vec<PathBuf> = std::env::var_os("PATH").map(|p| std::env::split_paths(&p).collect()).unwrap_or_default();
    let on_path = names.iter().flat_map(|n| dirs.iter().map(move |d| d.join(n))).find(|p| p.is_file());
    let windir = || std::env::var_os("WINDIR").or_else(|| std::env::var_os("SystemRoot"));
    on_path
        .or_else(|| windir().map(|w| PathBuf::from(w).join("System32").join("cscript.exe")).filter(|p| p.is_file()))
        .ok_or_else(|| BridgeError::new("cscript.exe が見つかりません。書式変換は Excel の入った Windows でだけ動きます。"))
}

fn decode(data: &[u8]) -> String {
    let (text, _, bad) = encoding_rs::SHIFT_JIS.decode(data);
    let text = if bad { String::from_utf8_lossy(data) } else { text };
    strip(&text).to_string()
}

#[derive(Clone, Debug)]
pub struct BridgeStep {
    /// bridge.vbs の段(英語)
    pub name: String,
    /// その時の VBScript Timer(真夜中からの秒)
    pub timer: Option<f64>,
    /// こちらが受け取った時刻(秒)
    pub at: f64,
}

/// cscript の終わり方と、通った段。結果ファイルが無いときに、画面へ出す手がかりも作る
#[derive(Clone, Debug, Default)]
pub struct RunOutput {
    pub code: i32,
    pub stdout: String,
    pub stderr: String,
    pub steps: Vec<BridgeStep>,
    pub wall_sec: f64,
}

impl RunOutput {
    /// 段ごとの秒。次の段までの Timer の差(真夜中をまたいだら 1 日足す)
    pub fn durations(&self) -> Vec<(String, f64)> {
        self.steps
            .iter()
            .enumerate()
            .map(|(i, st)| {
                let sec = self.steps.get(i + 1).map_or(0.0, |next| match (st.timer, next.timer) {
                    (Some(a), Some(b)) if b < a => b - a + 86400.0,
                    (Some(a), Some(b)) => b - a,
                    _ => next.at - st.at,
                });
                (st.name.clone(), sec.max(0.0))
            })
            .collect()
    }

    /// どこまで進んで、cscript が何を言ったか(画面と記録に出す)
    pub fn diagnosis(&self) -> String {
        let mut lines = vec![format!("終了コード {}", self.code)];
        let last = self.stdout.lines().filter_map(|l| l.strip_prefix("step\t")).last().and_then(|l| l.split('\t').next());
        lines.push(match last {
            Some(step) => format!("最後に通った段階: {step}"),
            None => "bridge.vbs が1行も動いていません(cscript がスクリプトを実行していません)。この PC で VBScript(.vbs)が動くか確かめてください。".into(),
        });
        let mut said = vec![strip(&self.stderr)];
        said.extend(self.stdout.lines().filter(|l| !strip(l).is_empty() && !l.starts_with("step\t") && !l.starts_with("excel\t")));
        let said = said.join("\n");
        let said: Vec<char> = strip(&said).chars().collect();
        if !said.is_empty() {
            lines.push(format!("cscript の出力: {}", said[said.len().saturating_sub(800)..].iter().collect::<String>()));
        }
        lines.join("\n")
    }
}

/// Excel の窓から、その Excel のプロセス番号(Windows だけ)
fn pid_of_window(hwnd: i64) -> Option<u32> {
    #[cfg(windows)]
    {
        let mut pid = 0u32;
        unsafe { windows_sys::Win32::UI::WindowsAndMessaging::GetWindowThreadProcessId(hwnd as isize as _, &mut pid) };
        return (hwnd != 0 && pid != 0).then_some(pid);
    }
    #[cfg(not(windows))]
    {
        let _ = hwnd;
        None
    }
}

/// cscript と、それが起こした Excel を止める。何をしたかの一言を返す
fn stop(child: &mut std::process::Child, excel_pid: Option<u32>) -> String {
    let _ = child.kill();
    let Some(pid) = excel_pid else { return "Excel が残っていたら、タスクマネージャーで終わらせてください。".into() };
    crate::procinfo::terminate(pid);
    let end = Instant::now() + Duration::from_secs(3);
    while crate::procinfo::is_alive(pid) && Instant::now() < end {
        std::thread::sleep(Duration::from_millis(100));
    }
    if crate::procinfo::is_alive(pid) {
        format!("Excel(プロセス {pid})を止められませんでした。タスクマネージャーで終わらせてください。")
    } else {
        format!("Excel(プロセス {pid})を止めました。")
    }
}

fn epoch() -> f64 {
    crate::launch_guard::now()
}

/// cscript で bridge.vbs を動かす。段はその場で受け取り(進み具合・時間)、中断と時間切れを見張る。
///
/// 中断: `cancel` が立ったら `cancel_file` を作る。bridge.vbs は区切りでそれを見て、Excel を閉じてから
/// 終了コード 10 で終わる。待っても終わらなければ、cscript と Excel を止める。
/// 時間切れも同じく両方を止める(cscript だけ止めると、見えない Excel がブックを掴んだまま残る)。
fn run(conf: &AppConfig, args: &[String], what: &str, watch: &Watch, cancel_file: &Path) -> Result<RunOutput, BridgeError> {
    // 試験だけ: 差し替えた bridge.vbs(Excel の代役つき)を動かす
    let script = std::env::var_os("FORMAT_CONVERTER_BRIDGE_VBS").map(PathBuf::from).unwrap_or_else(|| crate::app_config::asset(conf, crate::app_config::BRIDGE_REL));
    let exe = cscript_path()?;
    let mut cmd = Command::new(&exe);
    // //E:vbscript: .vbs の関連付けが変えられていても VBScript で動かす
    // //I: 既定が //B(エラーを出さない)に変えられていても、エラーと進み具合を出させる
    cmd.args(["//nologo", "//E:vbscript", "//I"]).arg(py_resolve(&script)).args(args);
    cmd.stdin(Stdio::null()).stdout(Stdio::piped()).stderr(Stdio::piped());
    #[cfg(windows)]
    {
        use std::os::windows::process::CommandExt;
        cmd.creation_flags(0x0800_0000); // CREATE_NO_WINDOW
    }
    logging::info(LOGGER, &format!("Excel ブリッジ({what}): {} //nologo //E:vbscript //I {} {}", exe.display(), script.display(), args.join(" ")));
    let t0 = Instant::now();
    let mut child = cmd.spawn().map_err(|e| BridgeError::new(format!("{what}: cscript を起動できませんでした({})。", logging::os_error_text(&e, &exe))))?;
    let (stdout, mut stderr) = (child.stdout.take().unwrap(), child.stderr.take().unwrap());

    let lines: Mutex<Vec<String>> = Mutex::default();
    let steps: Mutex<Vec<BridgeStep>> = Mutex::default();
    let excel_pid: Mutex<Option<u32>> = Mutex::new(None);
    let err_text = Arc::new(Mutex::new(String::new()));
    let mut cancel_at: Option<Instant> = None;
    let mut why = "";
    let mut stopped = String::new();
    let mut code = -1;
    std::thread::scope(|scope| {
        scope.spawn(|| {
            let mut reader = BufReader::new(stdout);
            let mut raw = vec![];
            while reader.read_until(b'\n', &mut raw).map(|n| n > 0).unwrap_or(false) {
                let line = decode(&raw);
                raw.clear();
                let p: Vec<&str> = line.split('\t').collect();
                if p[0] == "step" && p.len() >= 2 {
                    steps.lock().unwrap().push(BridgeStep { name: p[1].into(), timer: p.get(2).and_then(|t| parse_float(t)), at: epoch() });
                    (watch.on_step)(p[1]);
                } else if p[0] == "excel" && p.len() >= 2 {
                    *excel_pid.lock().unwrap() = parse_float(p[1]).and_then(|h| pid_of_window(h as i64));
                }
                lines.lock().unwrap().push(line);
            }
        });
        let err = err_text.clone();
        scope.spawn(move || {
            let mut raw = vec![];
            let _ = stderr.read_to_end(&mut raw);
            *err.lock().unwrap() = decode(&raw);
        });
        loop {
            if let Ok(Some(st)) = child.try_wait() {
                code = st.code().unwrap_or(-1);
                break;
            }
            if watch.cancel.load(Ordering::SeqCst) && cancel_at.is_none() {
                cancel_at = Some(Instant::now());
                logging::info(LOGGER, &format!("Excel ブリッジ({what})に中断を伝えます"));
                if let Err(e) = std::fs::write(cancel_file, "cancel") {
                    logging::warn(LOGGER, &format!("中断の合図を書けませんでした: {}", logging::os_error_text(&e, cancel_file)));
                }
            }
            if cancel_at.is_some_and(|t| t.elapsed() > CANCEL_GRACE) {
                why = "cancel";
            } else if t0.elapsed() > TIMEOUT {
                why = "timeout";
            }
            if !why.is_empty() {
                let pid = *excel_pid.lock().unwrap();
                stopped = stop(&mut child, pid);
                logging::warn(LOGGER, &format!("Excel ブリッジ({what})を止めました({why}): {stopped}"));
                code = child.wait().ok().and_then(|s| s.code()).unwrap_or(-1);
                break;
            }
            std::thread::sleep(Duration::from_millis(50));
        }
    });
    let out = RunOutput {
        code,
        stdout: lines.into_inner().unwrap().join("\n"),
        stderr: err_text.lock().unwrap().clone(),
        steps: steps.into_inner().unwrap(),
        wall_sec: t0.elapsed().as_secs_f64(),
    };
    logging::info(LOGGER, &format!("Excel ブリッジ({what})の終わり方: {:.1}秒 / {}", out.wall_sec, out.diagnosis().replace('\n', " / ")));
    let fail = |message: String, cancelled: bool, out: RunOutput| Err(BridgeError { message, cancelled, run: Some(out) });
    if why == "timeout" {
        return fail(format!("{what}が {} 秒で終わりませんでした。{stopped}\nExcel が確認の窓を出して止まっていなかったか、もう一度試して確かめてください。", TIMEOUT.as_secs()), false, out);
    }
    if cancel_at.is_some() && (code != 0 || !why.is_empty()) {
        return fail(format!("{what}を中断しました。{}", if why.is_empty() { "Excel は閉じました。" } else { &stopped }), true, out);
    }
    if code != 0 {
        let hint = match code {
            3 => "ファイルが見つかりません。".into(),
            4 => "Excel を起動できませんでした。Excel が入っているか確かめてください。".into(),
            5 => "ブックを開けませんでした。ほかの人が開いていないか、壊れていないかを確かめてください。".into(),
            6 => format!("原紙にシート「{}」がありません。", rules::SHEET_TPL),
            9 => "Excel ブリッジのスクリプトが途中で止まりました。".into(),
            EXIT_CANCELLED => "中断の合図が残っていました。".into(),
            _ => String::new(),
        };
        return fail(format!("{what}に失敗しました(終了コード {code})。{hint}\n{}", out.diagnosis()), false, out);
    }
    Ok(out)
}

// ------------------------------------------------------------------ 受け渡しの書式
pub fn esc(s: &str) -> String {
    s.replace('\\', "\\\\").replace('\t', "\\t").replace('\r', "\\r").replace('\n', "\\n")
}

pub fn unesc(s: &str) -> String {
    let mut out = String::with_capacity(s.len());
    let mut it = s.chars().peekable();
    while let Some(ch) = it.next() {
        let real = match (ch, it.peek()) {
            ('\\', Some('t')) => '\t',
            ('\\', Some('n')) => '\n',
            ('\\', Some('r')) => '\r',
            ('\\', Some('\\')) => '\\',
            _ => {
                out.push(ch);
                continue;
            }
        };
        it.next();
        out.push(real);
    }
    out
}

/// 行に切る(LF だけで切る。NEL や U+2028 では切らない)
fn read_lines(path: &Path) -> Result<Vec<String>, BridgeError> {
    let raw = std::fs::read(path).map_err(|e| BridgeError::new(format!("Excel ブリッジの結果を読めませんでした: {}", logging::os_error_text(&e, path))))?;
    // BOM が UTF-16 ならそれで、無ければ UTF-8
    let text = encoding_rs::UTF_8.decode(&raw).0.replace("\r\n", "\n");
    Ok(text.split('\n').filter(|l| !l.is_empty()).map(String::from).collect())
}

/// 1 行の項目。形が違えば「想定と違います」
struct Fields<'a>(Vec<&'a str>, &'a str);

impl<'a> Fields<'a> {
    fn of(line: &'a str) -> Fields<'a> {
        Fields(line.split('\t').collect(), line)
    }
    fn bad(&self) -> BridgeError {
        BridgeError::new(format!("読み取り結果の形が想定と違います: {}", self.1.chars().take(40).collect::<String>()))
    }
    fn s(&self, i: usize) -> Result<&'a str, BridgeError> {
        self.0.get(i).copied().ok_or_else(|| self.bad())
    }
    fn n(&self, i: usize) -> Result<i64, BridgeError> {
        self.s(i)?.trim().parse().map_err(|_| self.bad())
    }
    fn f(&self, i: usize) -> Result<f64, BridgeError> {
        parse_float(self.s(i)?).ok_or_else(|| self.bad())
    }
}

/// bridge.vbs read の出力 → 格子
pub fn parse_read_output(path: &Path, source: &str) -> Result<Book, BridgeError> {
    let mut sheets: Vec<Sheet> = vec![];
    let mut finished = false;
    for line in read_lines(path)? {
        let p = Fields::of(&line);
        match p.s(0)? {
            "END" => finished = p.n(1)? == sheets.len() as i64,
            "S" => {
                let visible = p.s(3)? == "1";
                let mut sh = Sheet::new(&unesc(p.s(2)?), visible, (p.n(4)?, p.n(5)?, p.n(6)?, p.n(7)?));
                // 9 列目: 中身を読んだか(0 = 隠しシート・使わないシート)
                sh.read = p.s(8).map(|v| v == "1").unwrap_or(visible);
                sheets.push(sh);
            }
            tag => {
                let Some(cur) = sheets.last_mut() else { return Err(p.bad()) };
                match tag {
                    "C" => {
                        let cell = Cell {
                            kind: p.s(3)?.chars().next().unwrap_or('e'),
                            text: unesc(p.s(4)?),
                            bold: Some(p.s(5)?).filter(|b| !b.is_empty()).map(|b| b == "1"),
                            color: Some(p.s(6)?.to_uppercase()).filter(|c| !c.is_empty()),
                        };
                        cur.cells.insert((p.n(1)?, p.n(2)?), cell);
                    }
                    "M" => cur.add_merge((p.n(1)?, p.n(2)?, p.n(3)?, p.n(4)?)),
                    "P" => cur.shapes.push(Shape { index: p.n(1)?, name: unesc(p.s(2)?), kind: p.n(3)?, top: p.f(4)?, left: p.f(5)? }),
                    _ => {}
                }
            }
        }
    }
    if !finished {
        return Err(BridgeError::new("旧書式ブックの読み取りが最後まで終わりませんでした(Excel 側で止まりました)。"));
    }
    Ok(Book { source: source.into(), sheets })
}

fn value_fields(v: &CellValue) -> [String; 2] {
    match v {
        CellValue::Empty => ["e".into(), String::new()],
        CellValue::Int(n) => ["n".into(), n.to_string()],
        CellValue::Float(f) => ["n".into(), py_float(*f)],
        CellValue::Text(s) => ["s".into(), esc(s)],
    }
}

fn font_fields(f: &Option<Font>) -> [String; 3] {
    match f {
        None => ["0".into(), String::new(), String::new()],
        Some(f) => ["1".into(), f.bold.map(|b| if b { "1" } else { "0" }).unwrap_or("").into(), f.color.clone().unwrap_or_default()],
    }
}

/// 配置計画 → bridge.vbs apply が読む行。cancel_file は中断の合図のファイル
pub fn plan_lines(plan: &Plan, cancel_file: Option<&Path>) -> Vec<String> {
    let row = |v: &[&str]| v.join("\t");
    let mut out = vec![
        row(&["names", rules::SHEET_OUTPUT_BASE, rules::SHEET_LOG_BASE, rules::SHEET_TPL]),
        row(&["opt", "keep_system", if plan.log.keep_system_rows { "1" } else { "0" }]),
    ];
    out.extend(cancel_file.map(cancel_line));
    out.push(format!("loghead\t{}", HEADER.join("\t")));
    for op in &plan.ops {
        out.push(match op {
            Op::Start { delete_from_row, clear } => format!("start\t{delete_from_row}\t{}\t{}", clear.0, clear.1),
            Op::AddPage { page, top, clear } => format!("page\t{page}\t{top}\t{}\t{}\t{}\t{}", clear.0, clear.1, rules::TPL_P2_ROW_FROM, rules::TPL_P2_ROW_TO),
            Op::Write { cell, value, font } => format!("write\t{cell}\t{}\t{}", value_fields(value).join("\t"), font_fields(font).join("\t")),
            Op::Unmerge(range) => format!("unmerge\t{range}"),
            Op::Merge(range) => format!("merge\t{range}"),
            Op::Shape { r#ref, sheet, index, page_row, top, left } => format!("shape\t{}\t{}\t{index}\t{page_row}\t{}\t{}", r#ref, esc(sheet), py_float(*top), py_float(*left)),
            Op::Log { event: e, copy_fail, paste_fail } => [
                "log".into(),
                e.page.to_string(),
                esc(&e.name),
                esc(&e.result),
                esc(&e.position),
                e.placed_row.to_string(),
                e.shape_ref.map(|r| r.to_string()).unwrap_or_default(),
                esc(copy_fail),
                esc(paste_fail),
                if e.page > 0 { format!("{}枚目", e.page) } else { String::new() },
                if e.placed_row > 0 { format!("{}行目", e.placed_row) } else { String::new() },
            ]
            .join("\t"),
            Op::PrintArea(range) => format!("printarea\t{range}"),
        });
    }
    out
}

fn cancel_line(path: &Path) -> String {
    format!("cancel\t{}", esc(&py_resolve(path).display().to_string()))
}

/// bridge.vbs read の指定: 使わないシート(rules::sheet_excluded と同じ決まり)と、中断の合図のファイル
pub fn read_option_lines(cancel_file: Option<&Path>) -> Vec<String> {
    let mut out = vec![format!("exclude\t{}", rules::OLD_SHEET_EXCLUDE.join("\t")), format!("prefix\t{}", esc(rules::OLD_SHEET_PREFIX))];
    out.extend(cancel_file.map(cancel_line));
    out
}

fn write_utf16(path: &Path, lines: &[String]) -> Result<(), BridgeError> {
    let text = format!("\u{feff}{}\r\n", lines.join("\r\n"));
    let bytes: Vec<u8> = text.encode_utf16().flat_map(u16::to_le_bytes).collect();
    std::fs::write(path, bytes).map_err(|e| BridgeError::new(format!("Excel ブリッジへ渡すファイルを書けませんでした: {}", logging::os_error_text(&e, path))))
}

#[derive(Debug, Default)]
pub struct ApplyResult {
    pub saved: Option<PathBuf>,
    /// 図形の番号 → ok / copy / paste
    pub shapes: HashMap<i64, String>,
    pub shape_errors: Vec<(i64, String)>,
    /// 転記は続けたが Excel が断ったこと
    pub warnings: Vec<String>,
}

pub fn parse_apply_result(path: &Path) -> Result<ApplyResult, BridgeError> {
    let mut res = ApplyResult::default();
    for line in read_lines(path)? {
        let p = Fields::of(&line);
        match p.s(0)? {
            "shape" => {
                res.shapes.insert(p.n(1)?, p.s(2)?.into());
                if p.s(2)? != "ok" {
                    res.shape_errors.push((p.n(1)?, format!("{}: {}", p.s(3)?, unesc(p.s(4)?))));
                }
            }
            "warn" => res.warnings.push(format!("{}: {} {}", p.s(1)?, p.s(2)?, unesc(p.s(3)?))),
            "done" => res.saved = Some(PathBuf::from(unesc(p.s(1)?))),
            _ => {}
        }
    }
    Ok(res)
}

// ------------------------------------------------------------------ Excel を使う2つ
/// 受け渡し用の、終わったら消えるフォルダ
struct TempDir(PathBuf);

impl TempDir {
    fn new(conf: &AppConfig, prefix: &str) -> Result<TempDir, BridgeError> {
        let dir = conf.work_dir().join(format!("{prefix}{}", &uuid::Uuid::new_v4().simple().to_string()[..8]));
        crate::paths::make_dirs(&dir).map_err(|(e, p)| BridgeError::new(format!("作業フォルダを作れませんでした: {}", logging::os_error_text(&e, &p))))?;
        Ok(TempDir(dir))
    }
    fn join(&self, name: &str) -> PathBuf {
        self.0.join(name)
    }
}

impl Drop for TempDir {
    fn drop(&mut self) {
        let _ = std::fs::remove_dir_all(&self.0);
    }
}

/// ほかのプログラムに渡す実際の場所
fn real(p: &Path) -> String {
    py_resolve(p).display().to_string()
}

pub fn read_book(conf: &AppConfig, path: &Path, watch: &Watch, timings: &mut Timings) -> Result<Book, BridgeError> {
    if !path.is_file() {
        return Err(BridgeError::new(format!("アクセス許可がないか、ファイルが存在しないため参照できません。\n{}", path.display())));
    }
    let tmp = TempDir::new(conf, "read_")?;
    let (out, flag, opts) = (tmp.join("book.tsv"), tmp.join("cancel.flag"), tmp.join("options.tsv"));
    write_utf16(&opts, &read_option_lines(Some(&flag)))?;
    let ran = match run(conf, &["read".into(), real(path), real(&out), real(&opts)], "旧書式ブックの読み取り", watch, &flag) {
        Ok(r) => r,
        Err(e) => {
            record(timings, e.run.as_ref(), "read", None);
            return Err(e);
        }
    };
    if !out.is_file() {
        record(timings, Some(&ran), "read", None);
        return Err(BridgeError::new(format!("旧書式ブックの読み取りが、結果を書かずに終わりました。\n{}", ran.diagnosis())));
    }
    let book = match parse_read_output(&out, &crate::pyval::name_of(path)) {
        Ok(b) => b,
        Err(e) => {
            record(timings, Some(&ran), "read", None);
            return Err(BridgeError::new(format!("{}\n{}", e.message, ran.diagnosis())));
        }
    };
    record(timings, Some(&ran), "read", Some(&book));
    // 使うシートの中身まで読めているか(bridge.vbs とこちらの決まりの食い違いを見逃さない)
    let missing: Vec<&str> = book.sheets.iter().filter(|s| s.visible && !rules::sheet_excluded(&s.name) && !s.read).map(|s| s.name.as_str()).collect();
    if !missing.is_empty() {
        return Err(BridgeError::new(format!("転記に使うシートが読まれていません(Excel ブリッジと決まりが食い違っています): {}", missing.join("、"))));
    }
    Ok(book)
}

/// Excel ブリッジの段の時間を `timings` に足す(失敗・中断でも、通ったところまで)
fn record(timings: &mut Timings, ran: Option<&RunOutput>, phase: &str, book: Option<&Book>) {
    let Some(ran) = ran else { return };
    let mut names = HashMap::new();
    for (i, sh) in book.iter().flat_map(|b| b.sheets.iter().enumerate()) {
        names.insert(i as i64 + 1, sh.name.clone());
        if sh.read && sh.visible {
            timings.sheets_read += 1;
            let (r1, c1, r2, c2) = sh.used;
            timings.cells_read += (r2 - r1 + 1).max(0) * (c2 - c1 + 1).max(0);
        } else {
            timings.sheets_skipped += 1;
        }
    }
    timings.rows.extend(bridge_rows(&ran.durations(), ran.wall_sec, phase, &names));
}

pub fn apply_plan(conf: &AppConfig, plan: &Plan, template: &Path, old_book: Option<&Path>, out_path: &Path, watch: &Watch, timings: &mut Timings) -> Result<ApplyResult, BridgeError> {
    if let Some(parent) = out_path.parent() {
        crate::paths::make_dirs(parent).map_err(|(e, p)| BridgeError::new(format!("出力フォルダを作れませんでした: {}", logging::os_error_text(&e, &p))))?;
    }
    let tmp = TempDir::new(conf, "apply_")?;
    let (flag, plan_file, result) = (tmp.join("cancel.flag"), tmp.join("plan.tsv"), tmp.join("result.tsv"));
    write_utf16(&plan_file, &plan_lines(plan, Some(&flag)))?;
    let args = ["apply".into(), real(&plan_file), real(template), old_book.map(real).unwrap_or_else(|| "-".into()), real(out_path), real(&result)];
    let ran = match run(conf, &args, "新書式への書き込み", watch, &flag) {
        Ok(r) => r,
        Err(e) => {
            record(timings, e.run.as_ref(), "apply", None);
            return Err(e);
        }
    };
    record(timings, Some(&ran), "apply", None);
    let res = if result.is_file() { parse_apply_result(&result)? } else { ApplyResult::default() };
    if res.saved.is_none() {
        return Err(BridgeError::new(format!("新書式への書き込みが最後まで終わりませんでした。\n{}", ran.diagnosis())));
    }
    Ok(res)
}

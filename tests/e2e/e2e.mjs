// 画面の通し試験。exe を起こし、全部の画面・ボタン・ダイアログを操作する(Excel は tests/fake_cscript が演じる)。
//   node tests/e2e/e2e.mjs --exe <exe> [--out <結果のフォルダ>]            ブラウザ版(--browser)
//   node tests/e2e/e2e.mjs --exe <exe> --window [--out <結果のフォルダ>]   デスクトップ版の窓(WebView2 につなぐ。Windows だけ)
// 1つの確認が失敗しても止めずに最後まで流し、結果を JSON と画面写真で残す。データは一時フォルダだけ。
import fs from "node:fs";
import net from "node:net";
import path from "node:path";
import { spawn } from "node:child_process";
import { ROOT, WINDOWS, tempDir, isolatedEnv, withFakeExcel, launch, launchBrowser, loadPlaywright, run, sleep } from "../../tools/lib.mjs";

const argv = process.argv.slice(2);
const arg = (k) => { const i = argv.indexOf(k); return i >= 0 ? argv[i + 1] : ""; };
const exe = path.resolve(arg("--exe"));
const windowMode = argv.includes("--window");
const out = path.resolve(arg("--out") || tempDir("e2e_out_"));
fs.mkdirSync(out, { recursive: true });

// 試験の材料: 旧書式4冊(英字名・日本語名)・読めないブック・Excel 以外・原紙のコピー・説明書
const work = tempDir("e2e_work_"), home = tempDir("e2e_home_");
const OLD = path.join(ROOT, "analysis", "fixtures", "old");
for (const c of ["7-1-2", "7-3-1-1", "11-3-1", "14-5"]) fs.copyFileSync(path.join(OLD, `${c}.xls`), path.join(work, `${c}.xls`));
for (const n of ["7-1-2_押し加工品段替え作業", "unknown", "noscript", "slow"]) fs.copyFileSync(path.join(OLD, "7-1-2.xls"), path.join(work, `${n}.xls`));
fs.writeFileSync(path.join(work, "memo.txt"), "memo\n");
fs.copyFileSync(path.join(ROOT, "templates_xlsx", "原紙_作業標準.xlsx"), path.join(work, "原紙_コピー.xlsx"));
fs.writeFileSync(path.join(work, "説明書.html"), "<html><body>説明書</body></html>");
const env = withFakeExcel(home, isolatedEnv(home), 0.6);
// 配布物の exe は、自分の隣(か、埋め込み)だけで動くことも確かめる
if (argv.includes("--alone")) delete env.FORMAT_CONVERTER_APP_ROOT;

const chromiumPw = loadPlaywright();
let app, browser, ctx, page, base;
if (windowMode) {
  const port = await new Promise((res) => { const s = net.createServer(); s.listen(0, "127.0.0.1", () => { const p = s.address().port; s.close(() => res(p)); }); });
  app = spawn(exe, [], { env: { ...env, FORMAT_CONVERTER_WEBVIEW_DEBUG_PORT: String(port) }, stdio: "ignore" });
  for (let i = 0; i < 120 && !browser; i++) {
    try { browser = await chromiumPw.chromium.connectOverCDP(`http://127.0.0.1:${port}`); } catch { await sleep(500); }
  }
  for (let i = 0; i < 120 && !page; i++) {
    page = browser.contexts().flatMap((c) => c.pages()).find((p) => p.url().includes("app.localhost")) || null;
    if (!page) await sleep(500);
  }
  ctx = page.context();
  base = "http://app.localhost";
} else {
  const { child, first } = launch(exe, ["--browser", "--launcher-protocol", "1"], env);
  app = child;
  base = JSON.parse(await first).url.replace(/\/$/, "");
  browser = await launchBrowser(chromiumPw);
  ctx = await browser.newContext({ viewport: { width: 1366, height: 900 }, acceptDownloads: false });
  page = await ctx.newPage();
}
let exited = null;
app.on("exit", (code) => { exited = code ?? -1; });
const cli = (...args) => run(exe, args, env);
const appState = () => { try { return JSON.parse(cli("--status").out).state; } catch { return ""; } };
console.log(`app: ${base}  窓: ${windowMode}  work: ${work}  out: ${out}`);

let token = "";
const results = [];
const pageErrors = [];

function record(id, title, ok, detail = "") {
  results.push({ id, title, ok, detail: String(detail).slice(0, 400) });
  console.log(`${ok ? "PASS" : "FAIL"} ${id} ${title}${detail ? " — " + String(detail).slice(0, 200) : ""}`);
}
async function check(id, title, fn) {
  // 前の確認で積もったお知らせが、次に押すボタンを隠さないように
  try { await page.evaluate(() => document.querySelectorAll(".toast").forEach((t) => t.remove())); } catch { /* 画面が無い */ }
  try {
    const detail = await fn();
    record(id, title, true, detail || "");
  } catch (e) {
    record(id, title, false, e.message || e);
    try { await page.screenshot({ path: path.join(out, `fail_${id}.png`), fullPage: true }); } catch {}
    // 開いたままのダイアログが次の確認の操作を止めないように閉じる
    try { await page.evaluate(() => document.querySelectorAll("dialog[open]").forEach((d) => d.close())); } catch {}
  }
}
function expect(cond, msg) { if (!cond) throw new Error(msg); }

page.on("pageerror", (e) => pageErrors.push(String(e)));
// 断り(4xx)は画面が知らせる正しい動きなので、ブラウザの「資源の読み込み失敗」は数えない
page.on("console", (m) => { if (m.type() === "error" && !m.text().startsWith("Failed to load resource")) pageErrors.push("console: " + m.text()); });

const go = async (p) => {
  await page.goto(`${base}${p}`, { waitUntil: "load" });
  await page.waitForFunction(() => window.APP && document.querySelector("#quit[data-wired]"));
  await page.waitForTimeout(400);
  token = await page.evaluate(() => window.APP.token);
};
async function toastAfter(action, timeout = 5000) {
  // 出ているお知らせに印を付けてから押し、印の無いお知らせを待つ(古いものは数が増えると消えるので、数では数えない)
  await page.evaluate(() => document.querySelectorAll(".toast").forEach((t) => { t.dataset.seen = "1"; }));
  await action();
  await page.waitForFunction(() => [...document.querySelectorAll(".toast")].some((t) => !t.dataset.seen), null, { timeout });
  const texts = await page.$$eval(".toast:not([data-seen])", (ts) => ts.map((t) => t.textContent));
  return texts[texts.length - 1].replace(/閉じる$/, "").replace(/記録番号.*/, "").trim();
}
async function waitJobDone(nameIncludes, timeout = 30000) {
  await page.waitForFunction((n) => {
    const l = document.getElementById("jobLabel"), s = document.getElementById("jobState");
    return l && s && l.textContent.includes(n) && ["完了", "失敗", "中断"].includes(s.textContent);
  }, nameIncludes, { timeout });
  return { state: await page.textContent("#jobState"), result: await page.textContent("#jobResult") };
}
async function waitIdle() {
  await page.waitForFunction(() => !document.getElementById("run").disabled, null, { timeout: 30000 });
}
const api = async (method, p, body) => page.evaluate(async ({ method, p, body, token }) => {
  const r = await fetch(p, { method, headers: { "X-Tool-Token": token, "Content-Type": "application/json" },
                             body: body ? JSON.stringify(body) : undefined });
  return { status: r.status, body: await r.json().catch(() => null) };
}, { method, p, body, token });

// ------------------------------------------------------------------ 書式変換
await go("/convert");
await check("C01", "初期表示(既定値・注記・空の一覧・版)", async () => {
  expect(await page.isChecked("#doText"), "文字列が既定で入っていない");
  expect(!(await page.isChecked("#doPhoto")) && !(await page.isChecked("#doShape")), "写真/図が既定で入っている");
  const pitch = await page.$eval("#pitch", (s) => s.options[s.selectedIndex].text);
  expect(pitch === "1行空け", `行間の既定が ${pitch}`);
  const opts = await page.$$eval("#pitch option", (o) => o.map((x) => x.text));
  expect(opts.join(",") === "空けなし,1行空け,2行空け,3行空け,4行空け,5行空け,6行空け", `行間の選択肢 ${opts}`);
  expect((await page.textContent("main")).includes("Z512-R01へ1行毎に空けて手直し前提で転記されます"), "frmMode の注記が無い");
  expect(!(await page.isHidden("#outEmpty")), "空の一覧の表示が無い");
  const ver = await page.textContent("header.ribbon");
  expect(/VER\d+\.\d+\.\d+/.test(ver), "版の表示が無い");
  await page.screenshot({ path: path.join(out, "C01_convert.png"), fullPage: true });
});
await check("C02", "対象を全部外して実行 → 断り", async () => {
  await page.uncheck("#doText");
  const t = await toastAfter(() => page.click("#run"));
  await page.check("#doText");
  expect(t.includes("転記対象を1つ以上選択してください"), t);
  return t;
});
await check("C03", "ブックを選ばずに実行 → 断り", async () => {
  await page.fill("#source", "");
  const t = await toastAfter(() => page.click("#run"));
  expect(t.includes("旧書式ブックを選んでください"), t);
  return t;
});
await check("C04", "無いパスで実行 → 断り", async () => {
  await page.fill("#source", path.join(work, "ない.xls"));
  const t = await toastAfter(() => page.click("#run"));
  expect(t.includes("ファイルが存在しない"), t);
  return t;
});
await check("C05", "Excel 以外のファイルで実行 → 断り", async () => {
  await page.fill("#source", path.join(work, "memo.txt"));
  const t = await toastAfter(() => page.click("#run"));
  expect(t.includes("Excel ブック"), t);
  return t;
});
await check("C06", "参照…: フォルダを辿り、Excel ブックだけが出て、選ぶと欄に入る", async () => {
  await page.fill("#source", "");
  await page.click("#browseSource");
  await page.waitForSelector("#browser[open]");
  await page.fill("#browsePath", work);
  await page.press("#browsePath", "Enter");
  await page.waitForFunction(() => [...document.querySelectorAll("#browseRows tr")].some((r) => r.textContent.includes("7-1-2.xls")));
  const note = await page.textContent("#browseNote");
  const noteClass = await page.getAttribute("#browseNote", "class");
  expect(noteClass.includes("status--ok"), `知らせが赤い: ${note}`);
  const names = await page.$$eval("#browseRows tr", (r) => r.map((x) => x.textContent.slice(1)));
  expect(names.includes("7-1-2.xls"), `一覧 ${names}`);
  expect(!names.includes("memo.txt"), "Excel 以外が出ている");
  await page.click("#browseUp");
  await page.waitForFunction((w) => document.getElementById("browsePath").value !== w, work);
  await page.fill("#browsePath", work);
  await page.click("#browseGo");
  await page.waitForFunction(() => [...document.querySelectorAll("#browseRows tr")].some((r) => r.textContent.includes("7-1-2.xls")));
  await page.click("#browseRows tr[data-file$='7-1-2.xls']");
  const v = await page.inputValue("#source");
  expect(v.endsWith("7-1-2.xls"), v);
  expect(!(await page.isVisible("#browser")), "ダイアログが閉じていない");
  return names.join(" ");
});
await check("C07", "パスで選んで転記 → 進み具合・経過時間・段 → 完了・結果・時間の内訳・転記ログ・出力一覧", async () => {
  await page.click("#run");
  await page.waitForFunction(() => document.getElementById("run").disabled, null, { timeout: 3000 });
  // 実行中: 中断ボタン・経過時間・段ごとの時間が出る
  await page.waitForFunction(() => !document.getElementById("cancelJob").hidden, null, { timeout: 3000 });
  await page.waitForFunction(() => document.querySelectorAll("#jobSteps li").length > 0, null, { timeout: 3000 });
  const elapsed = await page.textContent("#jobElapsed");
  expect(/^経過 .*秒$/.test(elapsed), `経過時間 ${elapsed}`);
  const job = await waitJobDone("7-1-2.xls");
  expect(job.state === "完了", `状態 ${job.state} ${job.result}`);
  await waitIdle();
  await page.waitForSelector("#resultCard:not([hidden])");
  const summary = await page.textContent("#resultSummary");
  expect(summary.includes("旧書式ページ数3") && summary.includes("新書式ページ数3") && summary.includes("24 件"), summary);
  expect(summary.includes("かかった時間"), `かかった時間が無い: ${summary}`);
  expect(await page.isHidden("#cancelJob"), "終わったのに中断ボタンが出ている");
  const timingRows = await page.$$eval("#timingRows tr", (r) => r.map((x) => x.textContent));
  for (const want of ["Excel の起動", "シート「作業標準１」を読む", "原紙の確認", "配置計画", "新書式へ書き込む", "保存"]) {
    expect(timingRows.some((t) => t.includes(want)), `内訳に「${want}」が無い: ${timingRows.join(" / ")}`);
  }
  expect((await page.textContent("#timingCsv")).includes("formatconverter_転記時間_"), "CSV の場所が出ていない");
  const logRows = await page.locator("#logRows tr").count();
  expect(logRows === 153, `転記ログ ${logRows} 行(VBA 151 + システム行 2 のはず)`);
  const outs = await page.locator("#outRows tr").count();
  expect(outs === 1, `出力一覧 ${outs}`);
  await page.screenshot({ path: path.join(out, "C07_result.png"), fullPage: true });
  return `${job.result} / ログ ${logRows} 行`;
});
await check("C08", "転記中にもう一度 → 「実行中です」の断り", async () => {
  await page.fill("#source", path.join(work, "7-3-1-1.xls"));
  await page.click("#run");
  const r = await api("POST", "/api/convert/start", { source: path.join(work, "14-5.xls"), do_text: true, pitch: 2 });
  await waitJobDone("7-3-1-1.xls");
  await waitIdle();
  expect(r.status === 409 && r.body.error.message.includes("実行中です"), JSON.stringify(r));
  return r.body.error.message;
});
await check("C09", "日本語名のブックを枠に落として転記", async () => {
  const file = path.join(work, "7-1-2_押し加工品段替え作業.xls");
  const b64 = fs.readFileSync(file).toString("base64");
  await page.fill("#source", "");
  await page.evaluate(({ b64, name }) => {
    const bin = Uint8Array.from(atob(b64), (c) => c.charCodeAt(0));
    const dt = new DataTransfer();
    dt.items.add(new File([bin], name, { type: "application/vnd.ms-excel" }));
    document.getElementById("drop").dispatchEvent(new DragEvent("drop", { dataTransfer: dt, bubbles: true, cancelable: true }));
  }, { b64, name: path.basename(file) });
  expect((await page.textContent("#dropName")) === path.basename(file), "ファイル名が枠に出ない");
  const t = await toastAfter(() => page.click("#run"));
  expect(t.includes("転記を始めました"), t);
  const job = await waitJobDone("押し加工品段替え作業");
  expect(job.state === "完了", job.result);
  await waitIdle();
  expect((await page.textContent("#dropName")) !== null, "");
  return job.result;
});
await check("C10", "枠を押してファイルを選んで転記", async () => {
  await page.fill("#source", "");
  const [chooser] = await Promise.all([page.waitForEvent("filechooser"), page.click("#drop")]);
  await chooser.setFiles(path.join(work, "14-5.xls"));
  expect((await page.textContent("#dropName")) === "14-5.xls", "選んだファイル名が出ない");
  await page.click("#run");
  const job = await waitJobDone("14-5.xls");
  expect(job.state === "完了", job.result);
  await waitIdle();
  return job.result;
});
await check("C11", "Excel 以外を枠に落とす → 注意", async () => {
  const t = await toastAfter(() => page.evaluate(() => {
    const dt = new DataTransfer();
    dt.items.add(new File(["x"], "memo.txt", { type: "text/plain" }));
    document.getElementById("drop").dispatchEvent(new DragEvent("drop", { dataTransfer: dt, bubbles: true, cancelable: true }));
  }));
  expect(t.includes("Excel ブック"), t);
  return t;
});
await check("C12", "読めないブック → 失敗の理由が画面に出る", async () => {
  await page.evaluate(() => { const i = document.getElementById("sourceFile"); i.value = ""; document.getElementById("dropName").textContent = ""; });
  await page.fill("#source", path.join(work, "unknown.xls"));
  await page.click("#run");
  const job = await waitJobDone("unknown.xls");
  await waitIdle();
  expect(job.state === "失敗" && job.result.includes("ブックを開けませんでした"), `${job.state} ${job.result}`);
  return job.result;
});
await check("C12b", "cscript が何も書かずに終わった → 段階と cscript の出力が画面に出る", async () => {
  await page.fill("#source", path.join(work, "noscript.xls"));
  await page.click("#run");
  const job = await waitJobDone("noscript.xls");
  await waitIdle();
  expect(job.state === "失敗", job.state);
  for (const want of ["結果を書かずに終わりました", "終了コード 0", "1行も動いていません", "スクリプト エンジンがありません"]) {
    expect(job.result.includes(want), `「${want}」がない: ${job.result}`);
  }
  expect(!job.result.includes("Errno"), job.result);
  const title = await page.textContent("#resultTitle");
  expect(title.includes("前回"), `失敗のあとも結果欄が「${title}」`);
  await page.screenshot({ path: path.join(out, "C12b_noscript.png"), fullPage: true });
  return job.result.replace(/\n/g, " / ");
});
await check("C13", "写真・図も選んで転記(11-3-1)、行間「空けなし」", async () => {
  await page.check("#doPhoto"); await page.check("#doShape");
  await page.selectOption("#pitch", { label: "空けなし" });
  await page.fill("#source", path.join(work, "11-3-1.xls"));
  await page.click("#run");
  const job = await waitJobDone("11-3-1.xls");
  await waitIdle();
  await page.uncheck("#doPhoto"); await page.uncheck("#doShape");
  await page.selectOption("#pitch", { label: "1行空け" });
  expect(job.state === "完了", job.result);
  await page.waitForFunction(() => document.getElementById("resultTitle").textContent === "転記が完了しました");
  return job.result;
});
await check("C14", "Excel で開く・出力フォルダを開く(Windows だけ出す)", async () => {
  const onWin = process.platform === "win32";
  if (!onWin) {
    expect(await page.isHidden("#openResult") && await page.isHidden("#openFolder"), "Windows 以外で開くボタンが出ている");
    expect((await page.locator("#outRows [data-open]").count()) === 0, "一覧に開くボタンが出ている");
    const r = await api("POST", "/api/convert/open-folder");
    expect(r.status === 400 && r.body.error.message.includes("Windows"), JSON.stringify(r));
    return "Windows 以外: ボタンは出ず、API は理由を返す";
  }
  const t1 = await toastAfter(() => page.click("#openResult"));
  const t2 = await toastAfter(() => page.click("#openFolder"));
  return `${t1} / ${t2}`;
});
await check("C15", "転記済みファイルの削除(選ばない・やめる・消す)", async () => {
  const before = await page.locator("#outRows tr").count();
  expect(before >= 4, `一覧 ${before}`);
  const t0 = await toastAfter(() => page.click("#deleteOutputs"));
  expect(t0.includes("選んでください"), t0);
  await page.locator("#outRows input[type=checkbox]").first().check();
  page.once("dialog", (d) => d.dismiss());
  await page.click("#deleteOutputs");
  await page.waitForTimeout(400);
  expect((await page.locator("#outRows tr").count()) === before, "やめたのに消えた");
  let msg = "";
  page.once("dialog", (d) => { msg = d.message(); d.accept(); });
  const t = await toastAfter(() => page.click("#deleteOutputs"));
  expect(msg.includes("1 件を削除します") && msg.includes("元に戻せません"), msg);
  const after = await page.locator("#outRows tr").count();
  expect(after === before - 1, `${before} → ${after}`);
  return `${t} / 確認文「${msg.replace(/\n/g, " ")}」`;
});
await check("C16", "説明書(見つからないときは VBA と同じ文言)", async () => {
  const t = await toastAfter(() => page.click("#manual"));
  expect(t.includes("説明書ファイルが見つかりません") && t.includes("パス:"), t);
  return t;
});
await check("C18", "中断: 実行中に押す → 確かめる → 「中断」で終わり、出力は増えない", async () => {
  const before = await page.locator("#outRows tr").count();
  await page.fill("#source", path.join(work, "slow.xls"));
  await page.click("#run");
  await page.waitForFunction(() => !document.getElementById("cancelJob").hidden, null, { timeout: 5000 });
  await page.waitForTimeout(1500);
  expect((await page.textContent("#resultTitle")).includes("前回"), "実行中なのに結果欄が「転記が完了しました」");
  // 中断ボタンは「転記実行」の隣
  const runBox = await page.locator("#run").boundingBox(), cancelBox = await page.locator("#cancelJob").boundingBox();
  expect(Math.abs(runBox.y - cancelBox.y) < 4 && cancelBox.x > runBox.x, "中断が転記実行の隣にない");
  // 写真用に、試験で積もったお知らせを片付けてから撮る
  await page.evaluate(() => document.querySelectorAll(".toast").forEach((t) => t.remove()));
  await page.screenshot({ path: path.join(out, "C18_running.png"), fullPage: true });
  // 1回目は確かめでやめる → 続いている
  page.once("dialog", (d) => d.dismiss());
  await page.click("#cancelJob");
  await page.waitForTimeout(800);
  const st = (await api("GET", "/api/jobs")).body;
  expect(st.busy && !st.running[0].cancel_requested, `やめたのに中断された ${JSON.stringify(st.running[0] || {})}`);
  // 2回目は中断する
  let asked = "";
  page.once("dialog", (d) => { asked = d.message(); d.accept(); });
  await page.click("#cancelJob");
  const job = await waitJobDone("slow.xls", 15000);
  await waitIdle();
  expect(asked.includes("中断しますか"), `確かめの文 ${asked}`);
  expect(job.state === "中断", `状態 ${job.state} ${job.result}`);
  expect(job.result.includes("中断しました") && job.result.includes("Excel は閉じました"), job.result);
  expect(await page.isHidden("#cancelJob"), "中断のあとも中断ボタンが出ている");
  const cls = await page.getAttribute("#jobResult", "class");
  expect(cls.includes("status--warn"), `中断の色 ${cls}`);
  expect((await page.textContent("#resultTitle")).includes("前回"), "結果欄が前回と分からない");
  const after = await page.locator("#outRows tr").count();
  expect(after === before, `出力が増えた ${before} → ${after}`);
  await page.screenshot({ path: path.join(out, "C18_cancelled.png"), fullPage: true });
  return job.result.replace(/\n/g, " / ");
});
await check("C17", "開き直しても前回の結果が出る", async () => {
  await go("/convert");
  await page.waitForSelector("#resultCard:not([hidden])");
  return await page.textContent("#resultSource");
});

// ------------------------------------------------------------------ 設定
await check("S01", "設定を開く(面4つ・状態2つ)", async () => {
  await go("/settings");
  const tabs = await page.$$eval(".tabs__bar .tab .tab__label", (t) => t.map((x) => x.textContent));
  expect(tabs.join(",") === "いまの状態,ファイルと既定,記録,この端末", tabs.join(","));
  await page.waitForFunction(() => document.querySelectorAll("#statusGrid .card").length === 2);
  await page.screenshot({ path: path.join(out, "S01_settings.png"), fullPage: true });
  return tabs.join(" / ");
});
await check("S02", "原紙: 使えないものは断り、使えるものは保存", async () => {
  await page.click("#tab-files");
  await page.fill("#template", path.join(work, "memo.txt"));
  const t1 = await toastAfter(() => page.click("#saveFiles"));
  expect(t1.includes("原紙として使えません"), t1);
  await page.fill("#template", path.join(work, "原紙_コピー.xlsx"));
  const t2 = await toastAfter(() => page.click("#saveFiles"));
  expect(t2.includes("保存しました"), t2);
  await page.fill("#template", "");
  await toastAfter(() => page.click("#saveFiles"));
  return `${t1} / ${t2}`;
});
await check("S03", "出力フォルダ: 書けない場所は断り、書ける場所は保存", async () => {
  await page.fill("#outputDir", path.join(work, "memo.txt", "書けない"));
  const t1 = await toastAfter(() => page.click("#saveFiles"));
  expect(t1.includes("書き込めません"), t1);
  await page.fill("#outputDir", path.join(work, "out2"));
  const t2 = await toastAfter(() => page.click("#saveFiles"));
  expect(t2.includes("保存しました"), t2);
  const st = await api("GET", "/api/convert/state");
  expect(st.body.output_dir.endsWith("out2"), st.body.output_dir);
  return `${t1} / ${t2}`;
});
await check("S04", "参照…(原紙はファイル、出力フォルダはフォルダ、説明書は html)", async () => {
  await page.click("[data-browse=template]");
  await page.fill("#browsePath", work); await page.press("#browsePath", "Enter");
  await page.waitForFunction(() => [...document.querySelectorAll("#browseRows tr")].some((r) => r.textContent.includes("原紙_コピー.xlsx")));
  expect(await page.isHidden("#browsePick"), "ファイルを選ぶのに「このフォルダにする」が出ている");
  await page.click("#browseRows tr[data-file$='原紙_コピー.xlsx']");
  expect((await page.inputValue("#template")).endsWith("原紙_コピー.xlsx"), "原紙の欄に入らない");
  await page.click("[data-browse=outputDir]");
  await page.fill("#browsePath", work); await page.press("#browsePath", "Enter");
  await page.waitForSelector("#browsePick:not([hidden])");
  await page.click("#browsePick");
  expect((await page.inputValue("#outputDir")) === work, await page.inputValue("#outputDir"));
  await page.click("[data-browse=manual]");
  await page.fill("#browsePath", work); await page.press("#browsePath", "Enter");
  await page.waitForFunction(() => [...document.querySelectorAll("#browseRows tr")].some((r) => r.textContent.includes("説明書.html")));
  const names = await page.$$eval("#browseRows tr", (r) => r.map((x) => x.textContent.slice(1)));
  expect(!names.some((n) => n.endsWith(".xls")), `説明書の参照に .xls が出ている ${names}`);
  await page.click("#browseRows tr[data-file$='説明書.html']");
  const t = await toastAfter(() => page.click("#saveDefaults"));
  expect(t.includes("保存しました"), t);
  return names.join(" ");
});
await check("S05", "行間の既定を変えると書式変換の初期値が変わる・説明書を開ける(Windows)", async () => {
  await page.selectOption("#pitch", { label: "2行空け" });
  await toastAfter(() => page.click("#saveDefaults"));
  await go("/convert");
  const pitch = await page.$eval("#pitch", (s) => s.options[s.selectedIndex].text);
  expect(pitch === "2行空け", pitch);
  const t = await toastAfter(() => page.click("#manual"));
  expect(process.platform === "win32" || t.includes("Windows"), t);
  await go("/settings"); await page.click("#tab-files");
  await page.selectOption("#pitch", { label: "1行空け" });
  await page.fill("#manual", "");
  await page.fill("#template", ""); await page.fill("#outputDir", path.join(work, "out2"));
  await toastAfter(() => page.click("#saveDefaults"));
  await toastAfter(() => page.click("#saveFiles"));
  return `${pitch} / ${t}`;
});
await check("S06", "記録: 最近の記録・絞り込み・記録番号で前後・下書き", async () => {
  await page.click("#tab-log");
  await page.waitForFunction(() => document.querySelectorAll("#logRows tr").length > 0, null, { timeout: 8000 });
  const problems = await page.locator("#logRows tr").count();
  await page.check("input[name=logOnly][value=all]");
  await page.click("#logReload");
  await page.waitForTimeout(500);
  const all = await page.locator("#logRows tr").count();
  expect(all >= problems, `${problems} → ${all}`);
  const rid = await page.locator("#logRows .ridlink").first().textContent();
  await page.fill("#logRid", rid.trim());
  await page.click("#logChainGo");
  await page.waitForSelector("#logChain[open]");
  const n = await page.locator("#logChain .timeline > li").count();
  expect(n > 0, "前後が出ない");
  await page.keyboard.press("Escape");
  await page.fill("#logKeepDays", "-1");
  const t1 = await toastAfter(() => page.click("#saveLog"));
  expect(t1.includes("残す日数"), t1);
  await page.fill("#logKeepDays", "90");
  const t2 = await toastAfter(() => page.click("#saveLog"));
  expect(t2.includes("保存"), t2);
  return `問題 ${problems} 件 / すべて ${all} 件 / 前後 ${n} 件 / ${t1}`;
});
await check("S07", "この端末・状態を再確認", async () => {
  await page.click("#tab-terminal");
  const txt = await page.textContent("#panel-terminal");
  expect(txt.includes("PC 名") && txt.includes("VER"), txt.slice(0, 120));
  await page.click("#tab-status");
  await page.click("#refresh");
  await page.waitForTimeout(500);
  return "ok";
});

await check("D01", "保存していない変更: 欄を変えると止めない・戻す/保存すると止められる(連携契約 v1)", async () => {
  await go("/settings");
  await page.click("#tab-files");
  await page.waitForTimeout(1500);
  expect(appState() === "ready", `開いただけで ${appState()}`);
  await page.selectOption("#pitch", { label: "3行空け" });
  let st = "";
  for (let i = 0; i < 20 && (st = appState()) !== "busy"; i++) await sleep(300);
  expect(st === "busy", `変えたのに ${st}`);
  const r = cli("--stop");
  expect(r.code === 3 && exited === null, `--stop: ${r.code} ${r.out}`);
  await page.selectOption("#pitch", { label: "1行空け" });
  await toastAfter(() => page.click("#saveDefaults"));
  for (let i = 0; i < 20 && (st = appState()) !== "ready"; i++) await sleep(300);
  expect(st === "ready", `保存したのに ${st}`);
  return r.out;
});

// ------------------------------------------------------------------ 画面の移り変わり
await check("N01", "レールで移っても画面のボタンが動く(書式変換 ⇄ 設定)", async () => {
  await page.click(".rail a[href='/convert']");
  await page.waitForSelector("#run");
  await page.uncheck("#doText");
  const t = await toastAfter(() => page.click("#run"));
  await page.check("#doText");
  expect(t.includes("転記対象"), t);
  await page.click(".rail a[href='/settings']");
  await page.waitForSelector("#settingsTabs");
  await page.click("#tab-files");
  expect(await page.isVisible("#saveFiles"), "設定の面が切り替わらない");
  return t;
});
await check("N02", "F1・F2 で画面を切り替える", async () => {
  await page.keyboard.press("F1");
  await page.waitForSelector("#run");
  await page.keyboard.press("F2");
  await page.waitForSelector("#settingsTabs");
  return "ok";
});
await check("N03", "画面の中のエラーが1つも出ていない", async () => {
  expect(pageErrors.length === 0, pageErrors.join(" | "));
});
await check("Q01", "終了ボタン → 終了しました・サーバが止まる", async () => {
  await go("/convert");
  const t = await toastAfter(() => page.click("#quit"));
  if (!windowMode) await page.waitForFunction(() => document.body.textContent.includes("終了しました"), null, { timeout: 5000 });
  for (let i = 0; i < 40 && exited === null; i++) await sleep(250);
  expect(exited === 0, `終了後の状態: ${exited}`);
  expect(appState() === "stopped", "終了後も「動いています」");
  return t;
});

try { await browser.close(); } catch { /* 窓はもう無い */ }
if (exited === null) { cli("--stop", "--force"); await sleep(1500); if (exited === null) app.kill(); }
fs.writeFileSync(path.join(out, "e2e_results.json"), JSON.stringify(results, null, 1));
const failed = results.filter((r) => !r.ok);
console.log(`\n${results.length - failed.length}/${results.length} passed`);
process.exit(failed.length ? 1 : 0);

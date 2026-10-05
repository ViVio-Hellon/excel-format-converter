/*
  書式変換(VBA frmMode)。判断はサーバ(presenters/convert.py)が済ませてある。
  ここは選んだものを送り、進み具合と結果を並べるだけ。
*/

import { api } from "../api.js";
import { toast, toastError } from "../toast.js";
import * as jobs from "../jobs.js";

const el = {};
let state = null;
let lastBusy = false;
let unwatch = null;

function options() {
  return {
    do_text: el.doText.checked, do_photo: el.doPhoto.checked, do_shape: el.doShape.checked,
    pitch: Number(el.pitch.value),
  };
}

function checkTargets() {
  const o = options();
  if (!o.do_text && !o.do_photo && !o.do_shape) {
    toast("転記対象を1つ以上選択してください。", "warn");
    return false;
  }
  return true;
}

async function run() {
  if (!checkTargets()) return;
  const file = el.sourceFile.files[0];
  try {
    let body;
    if (file) {
      const form = new FormData();
      form.append("file", file);
      const o = options();
      for (const k of ["do_text", "do_photo", "do_shape"]) form.append(k, o[k] ? "1" : "0");
      form.append("pitch", String(o.pitch));
      body = await api.postForm("/api/convert/upload", form);
    } else {
      body = await api.post("/api/convert/start", { source: el.source.value, ...options() });
    }
    toast(body.message || "転記を始めました", "ok");
    jobs.refresh();
  } catch (err) { toastError(err); }
}

// 転記の実行中と、直近の転記が失敗・中断したときは、下の結果欄が「その転記の結果」に見えないようにする
let latestFailed = false;
function renderResultTitle() {
  el.resultTitle.textContent = latestFailed ? "前回うまくいった転記の結果" : "転記が完了しました";
}

/** 秒 → 「12.3秒」「1分 5.2秒」(サーバの timing.seconds_text と同じ) */
function secText(sec) {
  const s = Number(sec) || 0;
  if (s >= 60) return `${Math.floor(s / 60)}分 ${(s % 60).toFixed(1)}秒`;
  return `${s.toFixed(1)}秒`;
}

/** 段ごとの時間: いまの段と最近の段(サーバが選んだ最大6段) */
function renderSteps(job) {
  const mark = { run: "▸", done: "✓", ng: "✕" };
  const rows = (job.steps || []).map((st) => {
    const li = document.createElement("li");
    li.className = `s-${st.state}`;
    const m = document.createElement("span"); m.textContent = mark[st.state] || "";
    const l = document.createElement("span"); l.textContent = st.label;
    const t = document.createElement("span"); t.className = "sec"; t.textContent = secText(st.elapsed_sec);
    li.append(m, l, t);
    return li;
  });
  el.jobSteps.replaceChildren(...rows);
  el.jobSteps.hidden = rows.length === 0;
}

function showJob(job) {
  const mine = job && job.kind === "convert";
  el.jobCard.hidden = !mine;
  latestFailed = !!(mine && (job.running || !job.ok));
  renderResultTitle();
  if (!mine) return;
  el.jobLabel.textContent = job.label;
  el.jobState.className = `job__state st st--${job.state_kind}`;
  el.jobState.textContent = job.state_label;
  el.jobPct.textContent = `${job.pct}%`;
  el.jobElapsed.textContent = `経過 ${secText(job.elapsed_sec)}`;
  el.jobBar.style.width = `${job.pct}%`;
  el.jobMessage.textContent = job.message || "";
  renderSteps(job);
  // 中断は実行中だけ。頼んだあとは押せない(Excel を閉じてから止まるまで少しかかる)
  el.cancelJob.hidden = !(job.running && job.cancellable);
  el.cancelJob.disabled = !!job.cancel_requested;
  el.cancelJob.lastChild.textContent = job.cancel_requested ? "中断しています…" : "中断";
  const done = !job.running;
  el.jobResult.hidden = !done;
  const kind = job.ok ? "ok" : (job.state === "cancelled" ? "warn" : "ng");
  el.jobResult.className = `status status--${kind}`;
  el.jobResult.textContent = done ? (job.ok ? job.summary : job.error) : "";
}

async function cancelJob() {
  if (!confirm("転記を中断しますか？\nExcel を閉じてから止まります(書きかけの出力ファイルは残りません)。")) return;
  el.cancelJob.disabled = true;
  try {
    const body = await api.post("/api/convert/cancel", {});
    toast(body.message || "中断を受け付けました。", "warn");
  } catch (err) { toastError(err); el.cancelJob.disabled = false; }
  jobs.refresh();
}

function onJobs(js) {
  const job = js.running[0] || js.recent.find((j) => j.kind === "convert");
  showJob(job);
  el.run.disabled = !!js.busy;
  if (!js.busy && lastBusy) reload();
  lastBusy = !!js.busy;
}

function cell(text, cls) {
  const td = document.createElement("td");
  td.textContent = text == null ? "" : String(text);
  if (cls) td.className = cls;
  return td;
}

function renderResult(last) {
  el.resultCard.hidden = !last || !last.ok;
  if (!last || !last.ok) return;
  const name = last.output.split(/[\\/]/).pop();
  el.resultSource.textContent = last.source.split(/[\\/]/).pop();
  const rows = [
    ["旧書式ページ数", `${last.old_pages}`],
    ["新書式ページ数", `${last.new_pages}`],
    ["転記した明細", `${last.details_written} 件`],
    ["出力ファイル", name],
  ];
  if (last.shapes_ok || last.shapes_failed) rows.push(["写真・図", `${last.shapes_ok} 個` + (last.shapes_failed ? `(失敗 ${last.shapes_failed})` : "")]);
  if ((last.timings || []).length) rows.push(["かかった時間", secText(last.total_sec)]);
  el.resultSummary.replaceChildren(...rows.map(([k, v]) => {
    const div = document.createElement("div");
    div.className = "check check--info";
    const dt = document.createElement("dt"); dt.textContent = k;
    const dd = document.createElement("dd");
    const s = document.createElement("span"); s.className = "v"; s.textContent = v;
    dd.appendChild(s); div.append(dt, dd);
    return div;
  }));
  el.openResult.dataset.name = name;
  el.openResult.hidden = !state.can_open;
  el.openFolder.hidden = !state.can_open;
  const timings = last.timings || [];
  el.timingBox.hidden = timings.length === 0;
  el.timingRows.replaceChildren(...timings.map((t) => {
    const tr = document.createElement("tr");
    tr.append(cell(t.label), cell(Number(t.sec).toFixed(1), "num"));
    return tr;
  }));
  el.timingCsv.textContent = last.timing_csv ? `1回ごとの時間は ${last.timing_csv} に残しています(Excel で開けます)。` : "";
  el.logCount.textContent = String(last.log_rows.length);
  el.logRows.replaceChildren(...last.log_rows.map((r) => {
    const tr = document.createElement("tr");
    tr.append(...r.map((v) => cell(v)));
    return tr;
  }));
}

function renderOutputs(list) {
  el.outEmpty.hidden = list.length > 0;
  el.outRows.replaceChildren(...list.map((f) => {
    const tr = document.createElement("tr");
    const pick = document.createElement("td");
    const cb = document.createElement("input");
    cb.type = "checkbox"; cb.value = f.name; cb.setAttribute("aria-label", `${f.name} を選ぶ`);
    pick.appendChild(cb);
    const open = document.createElement("td");
    if (state.can_open) {
      const b = document.createElement("button");
      b.type = "button"; b.className = "btn btn--find"; b.dataset.open = f.name; b.textContent = "Excel で開く";
      open.appendChild(b);
    }
    tr.append(pick, cell(f.name), cell(f.time, "t"), open);
    return tr;
  }));
}

function render(s) {
  state = s;
  if (!el.source.value && s.source_dir) el.source.placeholder = `${s.source_dir}\\…`;
  el.outDirText.textContent = s.output_dir;
  renderResult(s.last);
  renderOutputs(s.outputs);
}

async function reload() {
  try { render(await api.get("/api/convert/state")); } catch (err) { toastError(err); }
}

async function post(url, body) {
  try {
    const s = await api.post(url, body || {});
    render(s);
    if (s.message) toast(s.message, "ok");
  } catch (err) { toastError(err); }
}

/* ---------------- 参照(サーバ側のフォルダを辿ってブックを選ぶ) ---------------- */
const browser = {};
let browseSeq = 0;

async function browseTo(path) {
  // 続けて開いたとき、**後から頼んだ一覧だけを出す**(先に頼んだ遅い応答で上書きしない)
  const seq = ++browseSeq;
  try {
    const view = await api.get(`/api/fs/list?kind=book&path=${encodeURIComponent(path || "")}`);
    if (seq !== browseSeq) return;
    browser.path.value = view.path;
    browser.note.hidden = !view.message;
    browser.note.textContent = view.message;
    browser.note.className = `status status--${view.readable ? "ok" : "ng"}`;
    browser.up.disabled = !view.parent;
    browser.upPath = view.parent;
    const source = view.readable ? [...view.dirs, ...view.files] : view.roots;
    browser.rows.replaceChildren(...source.map((entry) => {
      const tr = document.createElement("tr");
      if (entry.is_dir) tr.dataset.dir = entry.path; else tr.dataset.file = entry.path;
      const td = document.createElement("td");
      const glyph = document.createElement("span");
      glyph.className = "gl"; glyph.textContent = entry.is_dir ? "▸" : "▪";
      td.append(glyph, document.createTextNode(entry.name));
      tr.appendChild(td);
      return tr;
    }));
  } catch (err) { toastError(err); }
}

function startBrowser() {
  for (const [k, id] of [["dialog", "browser"], ["path", "browsePath"], ["rows", "browseRows"],
                         ["note", "browseNote"], ["go", "browseGo"], ["up", "browseUp"]]) {
    browser[k] = document.getElementById(id);
  }
  el.browseSource.addEventListener("click", () => {
    browser.dialog.showModal();
    const start = el.source.value ? el.source.value.replace(/[\\/][^\\/]*$/, "") : (state.source_dir || "");
    browseTo(start);
  });
  browser.rows.addEventListener("click", (event) => {
    const dir = event.target.closest("tr[data-dir]");
    if (dir) { browseTo(dir.dataset.dir); return; }
    const file = event.target.closest("tr[data-file]");
    if (file) {
      el.source.value = file.dataset.file;
      clearFile();
      browser.dialog.close();
    }
  });
  browser.go.addEventListener("click", () => browseTo(browser.path.value));
  browser.path.addEventListener("keydown", (e) => { if (e.key === "Enter") { e.preventDefault(); browseTo(browser.path.value); } });
  browser.up.addEventListener("click", () => browseTo(browser.upPath));
}

/* ---------------- ファイルを送る ---------------- */
function clearFile() {
  el.sourceFile.value = "";
  el.dropName.textContent = "";
}

function startDrop() {
  el.sourceFile.addEventListener("change", () => {
    const f = el.sourceFile.files[0];
    el.dropName.textContent = f ? f.name : "";
    if (f) el.source.value = "";
  });
  for (const type of ["dragenter", "dragover"]) {
    el.drop.addEventListener(type, (e) => { e.preventDefault(); el.drop.classList.add("is-over"); });
  }
  for (const type of ["dragleave", "drop"]) {
    el.drop.addEventListener(type, () => el.drop.classList.remove("is-over"));
  }
  el.drop.addEventListener("drop", (e) => {
    e.preventDefault();
    const f = e.dataTransfer.files[0];
    if (!f) return;
    if (!/\.(xls|xlsx|xlsm)$/i.test(f.name)) { toast("Excel ブック(.xls / .xlsx / .xlsm)を落としてください。", "warn"); return; }
    const dt = new DataTransfer();
    dt.items.add(f);
    el.sourceFile.files = dt.files;
    el.dropName.textContent = f.name;
    el.source.value = "";
  });
  el.source.addEventListener("input", () => { if (el.source.value) clearFile(); });
}

export function start(first) {
  for (const id of ["source", "browseSource", "sourceFile", "drop", "dropName", "doText", "doPhoto", "doShape", "pitch",
                    "run", "manual", "outDirText", "jobCard", "jobLabel", "jobState", "jobPct", "jobElapsed", "cancelJob", "jobBar",
                    "jobMessage", "jobSteps", "timingBox", "timingRows", "timingCsv",
                    "jobResult", "resultCard", "resultTitle", "resultSource", "resultSummary", "openResult", "openFolder", "logCount",
                    "logRows", "outRows", "outEmpty", "deleteOutputs"]) {
    el[id] = document.getElementById(id);
  }
  startBrowser();
  startDrop();
  el.run.addEventListener("click", run);
  el.cancelJob.addEventListener("click", cancelJob);
  el.manual.addEventListener("click", () => post("/api/convert/manual"));
  el.openResult.addEventListener("click", () => post("/api/convert/open", { name: el.openResult.dataset.name }));
  el.openFolder.addEventListener("click", () => post("/api/convert/open-folder"));
  el.outRows.addEventListener("click", (e) => {
    const b = e.target.closest("[data-open]");
    if (b) post("/api/convert/open", { name: b.dataset.open });
  });
  el.deleteOutputs.addEventListener("click", () => {
    const names = [...el.outRows.querySelectorAll("input[type=checkbox]:checked")].map((c) => c.value);
    if (!names.length) { toast("削除するファイルを選んでください。", "warn"); return; }
    // VBA DeleteTransferredSheets と同じ確かめ方
    if (!confirm(`転記済みファイル ${names.length} 件を削除します。\nよろしいですか？(この操作は元に戻せません)`)) return;
    post("/api/convert/delete", { names });
  });
  if (unwatch) unwatch();
  unwatch = jobs.subscribe(onJobs);
  render(first);
  if (first.running) showJob(first.running);
}

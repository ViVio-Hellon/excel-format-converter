/*
  設定画面。判断はサーバが済ませてある。ここは受け取ったものを並べるだけ。
  (db-viewer の settings.js から、状態の並べ方・参照ダイアログ・記録タブを流用)
*/

import { api } from "../api.js";
import { toast, toastError } from "../toast.js";
import * as tabs from "../tabs.js";
import * as dirty from "../dirty.js";
import * as logTab from "./log_tab.js";

const el = {};
let LEVEL_LABEL = {};

function checkRow(check) {
  const row = document.createElement("div");
  row.className = `check check--${check.level}`;
  const dt = document.createElement("dt");
  dt.textContent = check.label;
  const dd = document.createElement("dd");
  const value = document.createElement("span");
  value.className = "v";
  value.textContent = check.value;
  dd.appendChild(value);
  if (check.detail) {
    const why = document.createElement("span");
    why.className = "why";
    why.textContent = check.detail;
    dd.appendChild(why);
  }
  row.append(dt, dd);
  return row;
}

function sectionCard(section) {
  const card = document.createElement("section");
  card.className = "card";
  const head = document.createElement("header");
  const badge = document.createElement("i");
  badge.className = `ib ib--sm ib--${section.badge_tone}`;
  badge.setAttribute("aria-hidden", "true");
  badge.textContent = section.mark;
  const title = document.createElement("h3");
  title.textContent = section.title;
  const level = document.createElement("span");
  level.className = `lv lv--${section.level}`;
  level.textContent = section.label || LEVEL_LABEL[section.level] || section.level;
  head.append(badge, title, level);
  const pad = document.createElement("div");
  pad.className = "pad";
  const list = document.createElement("dl");
  list.className = "checks";
  list.append(...section.checks.map(checkRow));
  pad.appendChild(list);
  if (section.action) {
    const row = document.createElement("div");
    row.className = "btn-row";
    const go = document.createElement("button");
    go.type = "button";
    go.className = "btn btn--find";
    go.dataset.goto = section.action.tab;
    const glyph = document.createElement("span");
    glyph.className = "gl";
    glyph.textContent = "▸";
    go.append(glyph, document.createTextNode(section.action.label));
    row.appendChild(go);
    pad.appendChild(row);
  }
  card.append(head, pad);
  return card;
}

function showReal(node, text, prefix = "→ ") {
  if (!node) return;
  node.hidden = !text;
  node.textContent = text ? `${prefix}${text}` : "";
}

function render(state) {
  LEVEL_LABEL = state.level_label || LEVEL_LABEL;
  el.statusGrid.replaceChildren(...state.sections.map(sectionCard));
  el.template.value = state.template;
  el.outputDir.value = state.output_dir;
  el.sourceDir.value = state.source_dir;
  el.manual.value = state.manual;
  el.pitch.value = String(state.pitch);
  showReal(el.templateReal, state.template_real);
  showReal(el.outputDirReal, state.output_dir_real);
  logTab.render(state.log);
  if (el.settingsTabs) tabs.setBadges(el.settingsTabs, state.tab_badges);
  shown = fieldValues();
}

/* 保存していない変更(連携契約 v1): サーバから受け取った値と、いまの欄が違うか */
const FIELDS = ["template", "outputDir", "sourceDir", "manual", "pitch", "logDir", "logKeepDays"];
let shown = "";

function fieldValues() {
  return JSON.stringify(FIELDS.map((id) => document.getElementById(id)?.value ?? null));
}

async function refresh() {
  try { render(await api.get("/api/settings/state")); } catch (err) { toastError(err); }
}

async function save(body) {
  try {
    const state = await api.post("/api/settings/save", body);
    render(state);
    toast(state.message || "保存しました", "ok");
  } catch (err) { toastError(err); }
}

/* ---------------- フォルダの参照(サーバ側のフォルダを辿る) ---------------- */
const browser = {};
let browseTarget = null;
let browseFile = false;
let browseKind = "book";
let browseSeq = 0;

async function browseTo(path) {
  // 後から頼んだ一覧だけを出す(先に頼んだ遅い応答で上書きしない)
  const seq = ++browseSeq;
  try {
    const view = await api.get(`/api/fs/list?path=${encodeURIComponent(path || "")}&kind=${browseKind}`);
    if (seq !== browseSeq) return;
    browser.note.hidden = !view.message;
    browser.note.textContent = view.message;
    browser.note.className = `status status--${view.readable ? "ok" : "ng"}`;
    browser.up.disabled = !view.parent;
    browser.upPath = view.parent;
    browser.pick.disabled = !view.readable;
    const rows = [];
    const source = view.readable ? [...view.dirs, ...view.files] : view.roots;
    for (const entry of source) {
      const tr = document.createElement("tr");
      if (entry.is_dir) tr.dataset.dir = entry.path;
      else tr.dataset.file = entry.path;
      tr.dataset.rowAction = "1";
      if (entry.name === view.picked) tr.setAttribute("aria-current", "true");
      const td = document.createElement("td");
      const glyph = document.createElement("span");
      glyph.className = "gl";
      glyph.textContent = entry.is_dir ? "▸" : "▪";
      td.append(glyph, document.createTextNode(entry.name));
      tr.appendChild(td);
      rows.push(tr);
    }
    browser.rows.replaceChildren(...rows);
  } catch (err) { toastError(err); }
}

function startBrowser() {
  for (const [key, id] of [["dialog", "browser"], ["path", "browsePath"],
                           ["rows", "browseRows"], ["note", "browseNote"],
                           ["go", "browseGo"], ["up", "browseUp"],
                           ["pick", "browsePick"], ["for", "browseFor"]]) {
    browser[key] = document.getElementById(id);
  }
  if (!browser.dialog) return;
  for (const button of document.querySelectorAll("[data-browse]")) {
    button.addEventListener("click", () => {
      browseTarget = document.getElementById(button.dataset.browse);
      // 原紙・説明書はファイルを選ぶ。それ以外はフォルダ
      browseFile = ["template", "manual"].includes(button.dataset.browse);
      browseKind = button.dataset.browse === "manual" ? "html" : "book";
      browser.pick.hidden = browseFile;
      const label = document.querySelector(`label[for="${button.dataset.browse}"]`);
      browser.for.textContent = label ? label.textContent : "";
      browser.dialog.showModal();
      browseTo(browseTarget.value);
    });
  }
  browser.rows.addEventListener("click", (event) => {
    const dir = event.target.closest("tr[data-dir]");
    if (dir) { browseTo(dir.dataset.dir); return; }
    const file = event.target.closest("tr[data-file]");
    if (file && browseFile && browseTarget) {
      browseTarget.value = file.dataset.file;
      browser.dialog.close();
      toast("ファイルを入れました。「保存」を押すと効きます。", "info");
      return;
    }
  });
  browser.go.addEventListener("click", () => browseTo(browser.path.value));
  browser.path.addEventListener("keydown", (event) => {
    if (event.key === "Enter") { event.preventDefault(); browseTo(browser.path.value); }
  });
  browser.up.addEventListener("click", () => browseTo(browser.upPath));
  browser.pick.addEventListener("click", () => {
    if (browseTarget) browseTarget.value = browser.path.value;
    browser.dialog.close();
    toast("フォルダを入れました。「保存」を押すと効きます。", "info");
  });
}

export function start(state) {
  for (const id of ["statusGrid", "template", "templateReal", "outputDir", "outputDirReal", "sourceDir", "manual",
                    "pitch", "saveFiles", "saveDefaults", "refresh", "settingsTabs"]) {
    el[id] = document.getElementById(id);
  }
  LEVEL_LABEL = state.level_label || {};
  tabs.attachAll();
  startBrowser();
  logTab.start(state, save);
  el.refresh.addEventListener("click", refresh);
  el.saveFiles.addEventListener("click", () => save({
    template: el.template.value, output_dir: el.outputDir.value, source_dir: el.sourceDir.value,
  }));
  el.saveDefaults.addEventListener("click", () => save({ pitch: Number(el.pitch.value), manual: el.manual.value }));
  el.statusGrid.addEventListener("click", (event) => {
    const go = event.target.closest("[data-goto]");
    if (go && el.settingsTabs) tabs.select(el.settingsTabs, go.dataset.goto);
  });
  render(state);
  // 画面を移ったら(欄が無くなったら)捨てたことになる
  dirty.register(() => el.template.isConnected && fieldValues() !== shown);
}

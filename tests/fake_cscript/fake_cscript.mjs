// 試験用: Excel の無い開発環境で cscript(と、その先の Excel)の代わりをする。**配布物では使わない。**
//   cscript //nologo //E:vbscript //I bridge.vbs read  <book> <out.tsv> [<options.tsv>]
//   cscript //nologo //E:vbscript //I bridge.vbs apply <plan.tsv> <template> <old|-> <out.xlsx> <result.tsv>
// 受け渡しの書式・段(step)・終了コード・中断の合図は本物の bridge.vbs と同じ。
// - read : ファイル名に分類No が入っていれば tests/golden/grids の格子を返す。無ければ「開けません」(終了コード 5)
//          noscript = 1行も動かずに 0 で終わる / slow = 20 秒かけて読む(中断の試験)
// - apply: 受け取った計画をそのまま out に写す(中身を試験で比べるため)。写真・図は全部成功。
//          原紙の名前に badpaste が入っていれば 1 つ目の図形は貼付失敗
// FAKE_EXCEL_DELAY(秒)で、それぞれに待ち時間を入れられる。0 のとき段の時計は 0.25 秒ずつ進む(答えが決まる)
import fs from "fs";
import path from "path";
import { fileURLToPath } from "url";

const HERE = path.dirname(fileURLToPath(import.meta.url));
const GRIDS = path.join(HERE, "..", "golden", "grids");
const CODES = ["7-3-1-1", "11-3-1", "7-1-2", "14-5"];
const DELAY = Number(process.env.FAKE_EXCEL_DELAY || "0");
const args = process.argv.slice(2);
const at = args.findIndex((a) => a.toLowerCase().endsWith(".vbs"));
const [mode, ...rest] = args.slice(at + 1);

const esc = (s) => String(s).replaceAll("\\", "\\\\").replaceAll("\t", "\\t").replaceAll("\r", "\\r").replaceAll("\n", "\\n");
const unesc = (s) => s.replace(/\\([tnr\\])/g, (_, c) => ({ t: "\t", n: "\n", r: "\r", "\\": "\\" })[c]);
const readTsv = (p) => fs.readFileSync(p).subarray(2).toString("utf16le").split("\r\n").filter(Boolean).map((l) => l.split("\t"));
const writeTsv = (p, lines) => fs.writeFileSync(p, Buffer.concat([Buffer.from([0xff, 0xfe]), Buffer.from(lines.join("\r\n") + "\r\n", "utf16le")]));
const sleep = (sec) => sec > 0 && Atomics.wait(new Int32Array(new SharedArrayBuffer(4)), 0, 0, sec * 1000);

let flag = "";
let ticks = 0;
let wait = 0;
let current = "";
function fail(code, msg) {
  fs.writeSync(2, msg + "\r\n");
  process.exit(code);
}
function step(name) {
  current = name.replace(/[^\x20-\x7e]/g, "?");
  const now = new Date();
  const timer = DELAY > 0 ? now.getHours() * 3600 + now.getMinutes() * 60 + now.getSeconds() + now.getMilliseconds() / 1000 : 1000 + 0.25 * ticks++;
  fs.writeSync(1, `step\t${current}\t${timer}\r\n`);
  if (flag && fs.existsSync(flag) && name !== "stop excel" && name !== "done") {
    const where = current;
    step("stop excel");
    fail(10, "cancelled at " + where);
  }
  sleep(wait);
}

if (mode === "read") {
  const [book, out, opts] = rest;
  const name = path.basename(book.replaceAll("\\", "/"));
  if (name.includes("noscript")) {
    // 入力エラー: 拡張子 ".vbs" のスクリプト エンジンがありません。(CP932)
    fs.writeSync(2, Buffer.from("93fc97cd83478389815b3a208a6792a38e7120222e766273222082cc8358834e838a8376836720834783938357839382aa82a082e882dc82b982f18142", "hex"));
    process.exit(0);
  }
  let excludes = [];
  if (opts) {
    for (const p of readTsv(opts)) {
      if (p[0] === "exclude") excludes = p.slice(1).map(unesc);
      if (p[0] === "cancel") flag = unesc(p[1]);
    }
  }
  const slow = name.includes("slow");
  const code = slow ? "7-1-2" : CODES.find((c) => name.includes(c));
  step("start read");
  step("start excel");
  step("open " + name);
  if (!code) {
    step("stop excel");
    fail(5, "cannot open: " + name.replace(/[^\x20-\x7e]/g, "?"));
  }
  const grid = JSON.parse(fs.readFileSync(path.join(GRIDS, code + ".json"), "utf-8"));
  const n = grid.sheets.length;
  wait = slow ? 0 : DELAY / (n + 6);
  step("create book.tsv");
  const lines = [];
  grid.sheets.forEach((sh, i) => {
    const used = sh.visible && !excludes.some((e) => sh.name.startsWith(e));
    step(`${used ? "read" : "skip"} sheet ${i + 1}/${n}`);
    if (slow && i === 0) for (let k = 0; k < 100; k++) { step(current); sleep(0.2); }
    lines.push(["S", i + 1, esc(sh.name), sh.visible ? 1 : 0, ...sh.used, used ? 1 : 0].join("\t"));
    if (!used) return;
    for (const [r, c, kind, text, bold, color] of sh.cells) {
      lines.push(["C", r, c, kind, esc(text), bold === null ? "" : bold ? 1 : 0, color ?? ""].join("\t"));
    }
    for (const m of sh.merges) lines.push(["M", ...m].join("\t"));
    const shapes = name.includes("shapes") && i === 0
      ? [{ name: "写真 1", type: 13, top: 300, left: 96 }, { name: "コメント 1", type: 4, top: 1, left: 1 }, { name: "矢印 2", type: 1, top: 450.5, left: 30.25 }]
      : sh.shapes || [];
    shapes.forEach((s, k) => lines.push(["P", k + 1, esc(s.name), s.type, s.top, s.left, 1].join("\t")));
  });
  lines.push("END\t" + n);
  writeTsv(out, lines);
  step("stop excel");
  step("done");
} else if (mode === "apply") {
  const [plan, template, old, out, result] = rest;
  const ops = readTsv(plan);
  for (const p of ops) if (p[0] === "cancel") flag = unesc(p[1]);
  wait = DELAY / 10;
  step("start apply");
  step("start excel");
  step("read plan");
  step("open " + path.basename(template));
  if (old !== "-") step("open " + path.basename(old));
  step("copy template");
  step("run plan");
  for (let i = 100; i <= ops.length; i += 100) step(`plan ${i}/${ops.length}`);
  step("save " + path.basename(out));
  writeTsv(out, ops.filter((p) => p[0] !== "cancel").map((p) => p.join("\t")));
  const res = [];
  let first = true;
  for (const p of ops) {
    if (p[0] !== "shape") continue;
    res.push(first && template.includes("badpaste") ? `shape\t${p[1]}\tpaste\t1004\tx` : `shape\t${p[1]}\tok\t\t`);
    first = false;
  }
  res.push("done\t" + esc(out));
  writeTsv(result, res);
  step("stop excel");
  step("done");
} else {
  fail(2, "usage");
}

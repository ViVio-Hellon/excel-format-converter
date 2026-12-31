#!/usr/bin/env node
// 配布用フォルダと zip を作る
//
//   node tools/make_exe_dist.mjs --exe src-tauri/target/release/ExcelFormatConverter.exe --out <フォルダ> [--zip] [--force]
//
// 入るもの: ExcelFormatConverter.exe・入口(Start.vbs・start.bat・stop.bat・launcher_check.bat・launcher_stop.bat)・
//   config\app.json・excel_bridge\bridge.vbs・同梱の原紙
// 要るものが 1 つでも欠けたら、入れてはいけないもの(*.py・手元のデータなど)が入ったら、失敗で終わる。
import fs from "node:fs";
import path from "node:path";
import zlib from "node:zlib";
import { pathToFileURL } from "node:url";
import { ROOT } from "./lib.mjs";

export const EXE_NAME = "ExcelFormatConverter.exe";
export const ENTRIES = ["Start.vbs", "start.bat", "stop.bat", "launcher_check.bat", "launcher_stop.bat"];
// exe が実行時に読むもの(exe のあるフォルダからの道)
export const RUNTIME_FILES = ["config/app.json", "excel_bridge/bridge.vbs", "templates_xlsx/原紙_作業標準.xlsx"];
const FORBIDDEN = [/\.pyw?$/i, /\.pyc$/i, /\.xls$/i, /^user_config\.json$/i, /^jobs\.json$/i];
const FORBIDDEN_DIRS = ["data", "logs", "output", "tests", ".git", "src-tauri", "app", "rs"];

class DistError extends Error {}

const inside = (p, parent) => {
  const r = path.relative(path.resolve(parent), path.resolve(p));
  return r === "" || (!r.startsWith("..") && !path.isAbsolute(r));
};

function walk(d) {
  const out = [];
  for (const e of fs.readdirSync(d, { withFileTypes: true })) {
    const p = path.join(d, e.name);
    if (e.isDirectory()) out.push(...walk(p));
    else out.push(p);
  }
  return out;
}

export function required(out) {
  return [EXE_NAME, ...ENTRIES, ...RUNTIME_FILES].map((r) => path.join(out, r));
}

export function check(out) {
  const missing = required(out).filter((p) => !fs.existsSync(p));
  if (missing.length) throw new DistError("要るものが欠けています: " + missing.join(", "));
  const bad = walk(out).filter((p) => FORBIDDEN.some((re) => re.test(path.basename(p))));
  bad.push(...FORBIDDEN_DIRS.map((d) => path.join(out, d)).filter((p) => fs.existsSync(p)));
  if (bad.length) throw new DistError("入れてはいけないものが入りました: " + bad.join(", "));
}

// ---------------------------------------------------------------- zip(名前は UTF-8 の印つき)
function crc32(buf) {
  if (zlib.crc32) return zlib.crc32(buf) >>> 0;
  let c, crc = 0xffffffff;
  for (const b of buf) {
    c = (crc ^ b) & 0xff;
    for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
    crc = (crc >>> 8) ^ c;
  }
  return (crc ^ 0xffffffff) >>> 0;
}

export function writeZip(zipPath, baseDir, folderName) {
  const files = walk(path.join(baseDir, folderName)).sort();
  const parts = [], central = [];
  let offset = 0;
  const now = new Date();
  const dosTime = (now.getHours() << 11) | (now.getMinutes() << 5) | (now.getSeconds() >> 1);
  const dosDate = ((now.getFullYear() - 1980) << 9) | ((now.getMonth() + 1) << 5) | now.getDate();
  for (const f of files) {
    const name = Buffer.from(path.relative(baseDir, f).split(path.sep).join("/"), "utf8");
    const data = fs.readFileSync(f);
    const comp = zlib.deflateRawSync(data);
    const crc = crc32(data);
    const local = Buffer.alloc(30);
    local.writeUInt32LE(0x04034b50, 0); local.writeUInt16LE(20, 4); local.writeUInt16LE(0x0800, 6);
    local.writeUInt16LE(8, 8); local.writeUInt16LE(dosTime, 10); local.writeUInt16LE(dosDate, 12);
    local.writeUInt32LE(crc, 14); local.writeUInt32LE(comp.length, 18); local.writeUInt32LE(data.length, 22);
    local.writeUInt16LE(name.length, 26); local.writeUInt16LE(0, 28);
    parts.push(local, name, comp);
    const cen = Buffer.alloc(46);
    cen.writeUInt32LE(0x02014b50, 0); cen.writeUInt16LE(20, 4); cen.writeUInt16LE(20, 6); cen.writeUInt16LE(0x0800, 8);
    cen.writeUInt16LE(8, 10); cen.writeUInt16LE(dosTime, 12); cen.writeUInt16LE(dosDate, 14);
    cen.writeUInt32LE(crc, 16); cen.writeUInt32LE(comp.length, 20); cen.writeUInt32LE(data.length, 24);
    cen.writeUInt16LE(name.length, 28); cen.writeUInt32LE(offset, 42);
    central.push(cen, name);
    offset += 30 + name.length + comp.length;
  }
  const cenBuf = Buffer.concat(central);
  const end = Buffer.alloc(22);
  end.writeUInt32LE(0x06054b50, 0); end.writeUInt16LE(files.length, 8); end.writeUInt16LE(files.length, 10);
  end.writeUInt32LE(cenBuf.length, 12); end.writeUInt32LE(offset, 16);
  fs.writeFileSync(zipPath, Buffer.concat([...parts, cenBuf, end]));
  return files.length;
}

export function build(out, { exe, force = false, makeZip = false } = {}) {
  out = path.resolve(out);
  if (inside(out, ROOT) && !force) throw new DistError(`ツールのフォルダの中には作れません: ${out}`);
  if (fs.existsSync(out) && fs.readdirSync(out).length) {
    if (!force) throw new DistError(`もう中身があります: ${out}(消してから作り直すか、--force)`);
    fs.rmSync(out, { recursive: true, force: true });
  }
  if (!exe || !fs.existsSync(exe)) throw new DistError("ExcelFormatConverter.exe が見つかりません。--exe で渡してください。");
  fs.mkdirSync(out, { recursive: true });
  const lines = [`配布物を作りました: ${out}`];
  fs.copyFileSync(exe, path.join(out, EXE_NAME));
  lines.push(`  ${EXE_NAME}(元: ${exe})`);
  for (const n of ENTRIES) fs.copyFileSync(path.join(ROOT, n), path.join(out, n)); // CP932 + CRLF のまま
  lines.push("  入口: " + ENTRIES.join("・"));
  for (const r of RUNTIME_FILES) {
    fs.mkdirSync(path.dirname(path.join(out, r)), { recursive: true });
    fs.copyFileSync(path.join(ROOT, r), path.join(out, r));
  }
  lines.push("  実行時に読むもの: " + RUNTIME_FILES.join("・"));
  check(out);
  if (makeZip) {
    const z = out + ".zip";
    const n = writeZip(z, path.dirname(out), path.basename(out));
    lines.push(`zip: ${z}(${n} 個)`);
  }
  return { out, lines };
}

function version() {
  try { return JSON.parse(fs.readFileSync(path.join(ROOT, "config", "app.json"), "utf8")).version; } catch { return "unknown"; }
}

if (process.argv[1] && import.meta.url === pathToFileURL(path.resolve(process.argv[1])).href) {
  const a = process.argv.slice(2);
  const val = (k) => { const i = a.indexOf(k); return i >= 0 ? a[i + 1] : undefined; };
  try {
    const { lines } = build(val("--out") || path.join(ROOT, "..", `作業標準書書式変換_VER${version()}`), {
      exe: val("--exe") || path.join(ROOT, "src-tauri", "target", "release", "ExcelFormatConverter.exe"),
      force: a.includes("--force"), makeZip: a.includes("--zip"),
    });
    console.log(lines.join("\n"));
  } catch (e) {
    console.error(e instanceof DistError ? e.message : e);
    process.exit(1);
  }
}

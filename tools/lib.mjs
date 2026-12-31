// 試験と配布物づくりの共通の部品(Node。CI と開発の PC だけで使う。現場の PC には要らない)
import { spawn, spawnSync } from "node:child_process";
import fs from "node:fs";
import os from "node:os";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { createRequire } from "node:module";

export const ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..");
export const WINDOWS = process.platform === "win32";

/** Rust 版の exe(開発・試験用のブラウザ版だけの入口)。FORMAT_CONVERTER_RUST_BIN で指定もできる */
export function rustBin() {
  const env = process.env.FORMAT_CONVERTER_RUST_BIN;
  if (env && fs.existsSync(env)) return env;
  for (const kind of ["release", "debug"]) {
    const p = path.join(ROOT, "rs", "target", kind, WINDOWS ? "format_converter.exe" : "format_converter");
    if (fs.existsSync(p)) return p;
  }
  return null;
}

export function tempDir(prefix) {
  return fs.mkdtempSync(path.join(os.tmpdir(), prefix));
}

/** 試験だけの置き場所(設定・ローカル領域・ログ)。本番の場所は触らない */
export function isolatedEnv(dir, extra = {}) {
  const env = {};
  for (const [k, v] of Object.entries(process.env)) {
    if (!k.startsWith("FORMAT_CONVERTER_") && !k.startsWith("LAUNCHER_CONTRACT")) env[k] = v;
  }
  return {
    ...env,
    FORMAT_CONVERTER_LOCAL_DIR: path.join(dir, "local"),
    FORMAT_CONVERTER_APP_ROOT: ROOT,
    FORMAT_CONVERTER_QUIET: "1",
    ...extra,
  };
}

/** 起こして、標準出力の 1 行目を待つ */
export function launch(exe, args, env) {
  const child = spawn(exe, args, { env, cwd: ROOT, stdio: ["ignore", "pipe", "ignore"] });
  const first = new Promise((resolve, reject) => {
    let buf = "";
    const t = setTimeout(() => reject(new Error("起動の知らせが来ません")), 90000);
    child.stdout.on("data", (d) => {
      buf += d.toString("utf8");
      const i = buf.indexOf("\n");
      if (i >= 0) { clearTimeout(t); resolve(buf.slice(0, i).trim()); }
    });
    child.on("exit", (code) => { clearTimeout(t); reject(new Error(`先に終わりました(${code})`)); });
  });
  return { child, first };
}

export function run(exe, args, env) {
  const r = spawnSync(exe, args, { env, cwd: ROOT, encoding: "utf8", timeout: 60000 });
  return { code: r.status, out: (r.stdout || "").trim() };
}

/** 画面を操作する Chromium(開発の環境では入っているものを使う) */
export function launchBrowser(playwright) {
  const local = "/opt/pw-browsers/chromium";
  return playwright.chromium.launch({ executablePath: fs.existsSync(local) ? local : undefined, args: ["--no-proxy-server"] });
}

export function loadPlaywright() {
  for (const from of [import.meta.url, path.join(spawnSync("npm", ["root", "-g"], { encoding: "utf8", shell: WINDOWS }).stdout.trim(), "x.js")]) {
    try { return createRequire(from)("playwright"); } catch { /* 次 */ }
  }
  throw new Error("playwright が見つかりません(tools で npm ci)");
}

export const sleep = (ms) => new Promise((r) => setTimeout(r, ms));

/** Excel の代わりをする cscript を PATH の先頭に置いた環境(tests/fake_cscript) */
export function withFakeExcel(dir, env, delay) {
  const fake = path.join(ROOT, "tests", "fake_cscript");
  let bin = fake;
  if (WINDOWS) {
    bin = path.join(dir, "bin");
    fs.mkdirSync(bin, { recursive: true });
    const r = spawnSync("rustc", [path.join(fake, "shim.rs"), "-o", path.join(bin, "cscript.exe")], { encoding: "utf8" });
    if (r.status !== 0) throw new Error("shim.rs をコンパイルできません: " + r.stderr);
  }
  const key = Object.keys(env).find((k) => k.toUpperCase() === "PATH") || "PATH";
  return { ...env, [key]: bin + path.delimiter + env[key], FAKE_CSCRIPT_MJS: path.join(fake, "fake_cscript.mjs"), FAKE_EXCEL_DELAY: String(delay) };
}

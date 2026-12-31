// 入口のファイルと配布物の試験
// - bat / vbs は CP932 + CRLF で、中身は exe の呼び出しだけ(連携契約 v1 §2・§8)
// - ランチャー用の bat は exe の終了コードをそのまま返し、pause を置かない
// - 配布物づくりは要るものが欠けたら・入れてはいけないものが入ったら失敗する。zip も作れる
import { test } from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";
import path from "node:path";
import { ROOT, tempDir } from "./lib.mjs";
import * as dist from "./make_exe_dist.mjs";

const raw = (n) => fs.readFileSync(path.join(ROOT, n));
const text = (n) => new TextDecoder("shift_jis", { fatal: true }).decode(raw(n));
const BATS = dist.ENTRIES.filter((n) => n.endsWith(".bat"));

test("CP932 と CRLF・BOM なし。日本語より前にコードページを決める", () => {
  for (const n of dist.ENTRIES) {
    const b = raw(n);
    assert.ok(text(n).includes("作業標準書 書式変換"), `${n} が CP932 で読めない`);
    assert.ok(!(b[0] === 0xef && b[1] === 0xbb), `${n} に BOM がある`);
    assert.ok(!b.toString("latin1").replace(/\r\n/g, "").includes("\n"), `${n} に LF だけの改行がある`);
    assert.equal(b.subarray(-2).toString("latin1"), "\r\n", n);
  }
  for (const n of BATS) {
    const t = text(n);
    assert.match(t.slice(0, t.indexOf("chcp 932")), /^[\x00-\x7f]+$/, n);
  }
  assert.match(fs.readFileSync(path.join(ROOT, ".gitattributes"), "utf8"), /^\*\.bat text eol=crlf$[\s\S]*^\*\.vbs text eol=crlf$/m);
});

test("中身は exe の呼び出しだけ(Python を呼ばない)", () => {
  for (const n of dist.ENTRIES) {
    assert.ok(!/python/i.test(text(n)), `${n} が Python を呼んでいる`);
    assert.ok(text(n).includes(dist.EXE_NAME), n);
  }
  assert.ok(text("Start.vbs").includes('""" --browser", 0, False'));
  assert.ok(text("start.bat").includes('"%EXE%" --browser %*'));
});

test("ランチャー用の bat は exe の終了コードを返し、pause を置かない", () => {
  assert.ok(text("launcher_check.bat").includes('start "" /b /wait "%EXE%" --status --text'));
  for (const n of ["launcher_stop.bat", "stop.bat"]) assert.ok(text(n).includes('start "" /b /wait "%EXE%" --stop %*'), n);
  for (const n of ["launcher_check.bat", "launcher_stop.bat", "stop.bat"]) {
    assert.ok(text(n).includes("exit /b %errorlevel%"), n);
    assert.ok(!/pause/i.test(text(n)), n);
  }
});

test("配布物: 要るものだけが入り、欠けたら・余計なものが入ったら失敗する", () => {
  const d = tempDir("exe_dist_");
  const exe = path.join(d, "x.exe");
  fs.writeFileSync(exe, "MZ fake");
  const { out } = dist.build(path.join(d, "out"), { exe, makeZip: true });
  assert.equal(fs.readFileSync(path.join(out, dist.EXE_NAME), "utf8"), "MZ fake");
  for (const n of [...dist.ENTRIES, ...dist.RUNTIME_FILES]) assert.deepEqual(fs.readFileSync(path.join(out, n)), raw(n), n);
  const zip = fs.readFileSync(out + ".zip");
  for (const n of ["out/ExcelFormatConverter.exe", "out/templates_xlsx/原紙_作業標準.xlsx"]) assert.ok(zip.includes(Buffer.from(n, "utf8")), n);
  fs.writeFileSync(path.join(out, "x.py"), "");
  assert.throws(() => dist.check(out));
  fs.unlinkSync(path.join(out, "x.py"));
  dist.check(out);
  fs.unlinkSync(path.join(out, "excel_bridge", "bridge.vbs"));
  assert.throws(() => dist.check(out));
  assert.throws(() => dist.build(path.join(d, "none"), { exe: path.join(d, "none.exe") }));
});

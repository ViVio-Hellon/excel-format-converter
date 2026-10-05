"""bridge.vbs を Wine で実際に動かす(Excel の代わりに VBScript で書いた偽の Excel を使う)。

構文の試験(test_bridge_vbs_parse.py)では、Excel を動かす中身は1行も実行されない。
ここでは tests/vbs/fake_excel.vbs を bridge.vbs の写しに足して、読み取り(read)と書き込み(apply)を
最初から最後まで走らせ、結果を次と突き合わせる。
- read : 旧書式4冊の格子(tests/golden/grids)── VBA が見るのと同じ値・書体・結合が戻ること
- apply: VBA 実出力(tests/golden/expected)と、試験用の再現(sheet_replay)── 同じシートになること

写しで変えるのは、Wine の VBScript では書けない・動かない3点だけ(fake_excel.vbs の頭書き):
Excel の起動、`.Type` / `.End(` の名前、標準エラー。Wine に無い組み込み関数(Join・ChrW)は
tests/vbs/wine_shims.vbs で足す。Windows の本物の Excel での確認は別に要る。
"""
from __future__ import annotations

import os
import re
import shutil
import subprocess
import tempfile
import unittest
from pathlib import Path
from typing import Any, Optional

from format_converter.excel_bridge import runner
from format_converter.excel_bridge.runner import esc, unesc
from format_converter.tenki.model import book_from_dict
from format_converter.tenki.placer import plan_transfer
from format_converter.tenki import rules
from format_converter.tenki.rules import Options

from .sheet_replay import ReplaySheet, addr, load
from .test_golden import CODES, template_sheet

ROOT = Path(__file__).resolve().parent.parent
VBS = ROOT / "format_converter" / "excel_bridge" / "bridge.vbs"
FAKE = Path(__file__).resolve().parent / "vbs" / "fake_excel.vbs"
SHIMS = Path(__file__).resolve().parent / "vbs" / "wine_shims.vbs"


def script_under_test() -> str:
    """bridge.vbs の写し + 偽の Excel。変える箇所は数を確かめる(bridge.vbs が変わったら気づく)。"""
    src = VBS.read_bytes().decode("ascii").replace("\r\n", "\n")
    for old, new in (('Set xl = CreateObject("Excel.Application")', "Set xl = New FakeExcel"),
                     ("WScript.StdErr.WriteLine msg", 'WScript.Echo "FAIL" & vbTab & code & vbTab & msg')):
        assert src.count(old) == 1, old
        src = src.replace(old, new)
    src, n = re.subn(r"\.Type\b", ".ShapeType", src)
    assert n == 2, n
    src, n = re.subn(r"\.End\(", ".EndAt(", src)
    assert n == 1, n
    extra = [f.read_bytes().decode("ascii").replace("\r\n", "\n") for f in (FAKE, SHIMS)]
    return "\n".join([src, *extra]).replace("\n", "\r\n")


# ------------------------------------------------------------------ 偽の Excel が読むブック
def _tab(*xs: Any) -> str:
    return "\t".join(str(x) for x in xs)


def _bold(b: Optional[bool]) -> str:
    return "" if b is None else ("1" if b else "0")


def _has_format(cell: list) -> bool:
    """空のセルでも bridge.vbs が書き出すもの(R14: 既定でない書体)。"""
    _, _, _, _, bold, color = cell
    return bold is None or color is None or bold is True or color != "000000"


def grid_book_lines(grid: dict, extra_shapes: Optional[dict[str, list[dict]]] = None) -> list[str]:
    out = []
    for sh in grid["sheets"]:
        r1, c1, r2, c2 = sh["used"]
        out.append(_tab("sheet", esc(sh["name"]), -1 if sh["visible"] else 0, r1, c1, r2, c2))
        for cell in sh["cells"]:
            r, c, kind, text, bold, color = cell
            if kind == "e" and not _has_format(cell):
                continue
            out.append(_tab("cell", r, c, kind, esc(text), _bold(bold), color or "", "General", ""))
        for m in sh["merges"]:
            out.append(_tab("merge", *m))
        for s in list(sh.get("shapes", [])) + list((extra_shapes or {}).get(sh["name"], [])):
            out.append(_tab("shape", esc(s["name"]), s["type"], s["top"], s["left"], -1 if s.get("visible", True) else 0))
    return out


# Excel が「数字だけの文字」を数値にするとき、全角の空白・数字も扱う(Wine には ChrW が無いので渡す)
CHARS_LINE = _tab("chars", "\u3000", "".join(chr(0xFF10 + i) for i in range(10)))


def template_book_lines(template: dict) -> list[str]:
    out = [CHARS_LINE, _tab("sheet", esc(template["name"]), -1, 0, 0, 0, 0)]
    for c in template["cells"]:
        v = c["v"]
        kind = "e" if v is None else ("s" if isinstance(v, str) else "n")
        font = c["font"]
        out.append(_tab("cell", c["r"], c["c"], kind, esc("" if v is None else str(v)), _bold(font["bold"]),
                        font["color"] or "", esc(c["fmt"]), esc(font["name"] or "")))
    for m in template["merges"]:
        out.append(_tab("merge", *m))
    out.append(_tab("printarea", template["print_area"].split("!")[1]))
    for b in template["row_breaks"]:
        out.append(_tab("break", b))
    return out


def write_utf16(path: Path, lines: list[str]) -> Path:
    path.write_bytes(("\r\n".join(lines) + "\r\n").encode("utf-16"))
    return path


# ------------------------------------------------------------------ 偽の Excel が保存したブック
def parse_saved(path: Path) -> list[dict]:
    sheets: list[dict] = []
    cur: dict = {}
    for line in runner._lines(path):
        p = line.split("\t")
        if p[0] == "sheet":
            cur = {"name": unesc(p[1]), "used": [int(x) for x in p[2:6]], "values": {}, "fonts": {},
                   "merges": [], "print_area": "", "breaks": [], "shapes": []}
            sheets.append(cur)
        elif p[0] == "v":
            text = unesc(p[4])
            cur["values"][(int(p[1]), int(p[2]))] = float(text) if p[3] == "n" else text
        elif p[0] == "f":
            cur["fonts"][(int(p[1]), int(p[2]))] = {"name": unesc(p[3]) or None,
                                                    "bold": None if p[4] == "" else p[4] == "1",
                                                    "color": p[5] or None}
        elif p[0] == "m":
            cur["merges"].append([int(x) for x in p[1:5]])
        elif p[0] == "pa":
            cur["print_area"] = p[1] if len(p) > 1 else ""
        elif p[0] == "br":
            cur["breaks"].append(int(p[1]))
        elif p[0] == "shape":
            cur["shapes"].append({"name": unesc(p[1]), "type": int(p[2]), "top": float(p[3]), "left": float(p[4])})
    return sheets


def _num(v: Any) -> Any:
    """1 と 1.0 を同じに扱う(Excel では数値はすべて Double)。"""
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        return float(v)
    return v


def value_map(sheet: dict) -> dict[str, Any]:
    return {addr(*k): _num(v) for k, v in sheet["values"].items()}


def meiryo_fonts(sheet: dict) -> dict[str, dict]:
    return {addr(*k): f for k, f in sheet["fonts"].items() if f["name"] == "Meiryo UI"}


def log_rows(sheet: dict) -> list[list[Optional[str]]]:
    """転記ログの2行目から、先頭5列(処理日時は除く)。"""
    last = max([k[0] for k in sheet["values"]] or [1])
    rows = []
    for r in range(2, last + 1):
        row = []
        for c in range(1, 6):
            v = sheet["values"].get((r, c))
            if isinstance(v, float) and v.is_integer():
                v = str(int(v))
            row.append(v)
        rows.append(row)
    return rows


# ------------------------------------------------------------------ Wine で動かす
@unittest.skipUnless(shutil.which("wine"), "Wine が無い(Windows では実物の Excel で確かめる)")
class BridgeVbsRunTest(unittest.TestCase):
    maxDiff = None

    @classmethod
    def setUpClass(cls):
        cls.tmp = tempfile.TemporaryDirectory()
        cls.dir = Path(cls.tmp.name)
        (cls.dir / "bridge_under_test.vbs").write_bytes(script_under_test().encode("ascii"))
        write_utf16(cls.dir / "template.book", template_book_lines(load("template.json")))
        cls.env = dict(os.environ, WINEDEBUG="-all",
                       WINEPREFIX=os.environ.get("WINEPREFIX", str(cls.dir / "wine")))

    @classmethod
    def tearDownClass(cls):
        cls.tmp.cleanup()

    def cscript(self, *args: str) -> str:
        # cscript は "/" で始まる引数をオプションと読むので、作業フォルダから相対で渡す
        for attempt in (1, 2):
            try:
                proc = subprocess.run(["wine", "cscript", "//nologo", "bridge_under_test.vbs", *args],
                                      capture_output=True, timeout=600, cwd=self.dir, env=self.env)
                break
            except (OSError, subprocess.SubprocessError):
                if attempt == 2:
                    raise
        return proc.stdout.decode("utf-8", "replace").replace("\r", "")

    def assert_finished(self, out: str) -> None:
        fails = [ln for ln in out.splitlines() if ln.startswith("FAIL")]
        self.assertEqual(fails, [], out[-1500:])
        self.assertIn("step\tdone", out, out[-1500:])

    @staticmethod
    def calls(out: str) -> int:
        """偽の Excel が数えた問い合わせの回数(本物の Excel では1回ずつがプロセスをまたぐ遅い呼び出し)。"""
        return int([ln for ln in out.splitlines() if ln.startswith("fake_calls\t")][-1].split("\t")[1])

    def read_options(self, name: str, cancel: str = "") -> str:
        lines = runner.read_option_lines()
        if cancel:
            lines.append(f"cancel\t{cancel}")
        write_utf16(self.dir / name, lines)
        return name

    # ---------------------------------------------------------------- read
    def test_read_matches_golden_grids(self):
        """使わないシートを指定せずに読む(全部のシートの中身)と、格子と同じ。"""
        self.check_read(with_options=False)

    def test_read_with_options_skips_unused_sheets(self):
        """転記と同じ指定で読むと、RA・改訂履歴などは名前だけ。転記に使うシートは格子と同じ。"""
        self.check_read(with_options=True)

    def check_read(self, with_options: bool):
        for code in CODES:
            with self.subTest(code=code):
                grid = load(f"grids/{code}.json")
                write_utf16(self.dir / f"{code}.book", grid_book_lines(grid))
                out_tsv = self.dir / f"{code}.read.tsv"
                extra = [self.read_options(f"{code}.opts")] if with_options else []
                out = self.cscript("read", f"{code}.book", out_tsv.name, *extra)
                self.assert_finished(out)
                got = runner.parse_read_output(out_tsv, code)
                runner._check_read_sheets(got)
                self.assertEqual(len(got["sheets"]), len(grid["sheets"]))
                for g, want in zip(got["sheets"], grid["sheets"]):
                    self.assertEqual((g["name"], g["visible"], g["used"]), (want["name"], want["visible"], want["used"]))
                    used = want["visible"] and not (with_options and rules.sheet_excluded(want["name"]))
                    self.assertEqual(g["read"], used, g["name"])
                    exp_cells = [] if not used else [
                        c for c in want["cells"] if c[2] != "e" or _has_format(c)]
                    # 日付の文字は CStr の地域設定に依るので種類だけ比べる(Wine は英語圏の書き方)
                    norm = lambda cells: sorted([r, c, k, None if k == "d" else t, b, col]
                                                for r, c, k, t, b, col in cells)
                    self.assertEqual(norm(g["cells"]), norm(exp_cells), g["name"])
                    self.assertEqual(sorted(g["merges"]), sorted(want["merges"]) if used else [])
                # 読んだ格子は、そのまま転記に使える。転記の計画は全部読んだときと同じ
                # (日付の文字は Windows の地域設定で決まる。Wine は英語圏の書き方なので元の文字に戻す)
                dates = {(sh["name"], c[0], c[1]): c[3] for sh in grid["sheets"] for c in sh["cells"] if c[2] == "d"}
                for sh in got["sheets"]:
                    sh["cells"] = [[r, c, k, dates.get((sh["name"], r, c), t), b, col] for r, c, k, t, b, col in sh["cells"]]
                plan = plan_transfer(book_from_dict(got), template_sheet(), Options())
                full = plan_transfer(book_from_dict(grid), template_sheet(), Options())
                self.assertEqual(plan.ops, full.ops)
                print(f"\n  [{code}] 読み取りの問い合わせ {'指定あり' if with_options else '指定なし'}: {self.calls(out)} 回",
                      end="")

    def test_steps_carry_a_timer(self):
        """段の行は「step <TAB> 段 <TAB> Timer」(Python はこの差で段の時間を測る)。"""
        grid = load("grids/7-3-1-1.json")
        write_utf16(self.dir / "timer.book", grid_book_lines(grid))
        out = self.cscript("read", "timer.book", "timer.read.tsv", self.read_options("timer.opts"))
        steps = [ln.split("\t") for ln in out.splitlines() if ln.startswith("step\t")]
        self.assertEqual([s[1] for s in steps][:3], ["start read", "start excel", "open timer.book"])
        self.assertIn(["skip sheet 3/3"], [[s[1]] for s in steps])
        for s in steps:
            self.assertEqual(len(s), 3, s)
            float(s[2])

    def test_cancel_file_stops_the_read(self):
        (self.dir / "stop.flag").write_text("cancel", encoding="ascii")
        grid = load("grids/7-1-2.json")
        write_utf16(self.dir / "cancel.book", grid_book_lines(grid))
        out = self.cscript("read", "cancel.book", "cancel.read.tsv", self.read_options("cancel.opts", "stop.flag"))
        self.assertIn("FAIL\t10\tcancelled at create cancel.read.tsv", out)
        self.assertIn("fake_calls", out)          # Excel を閉じてから止まった(Quit が呼ばれた)

    def test_cancel_file_stops_the_apply(self):
        (self.dir / "stop2.flag").write_text("cancel", encoding="ascii")
        plan = plan_transfer(book_from_dict(load("grids/7-1-2.json")), template_sheet(), Options())
        lines = runner.plan_lines(plan)
        lines.insert(2, "cancel\tstop2.flag")
        write_utf16(self.dir / "cancel.plan.tsv", lines)
        out = self.cscript("apply", "cancel.plan.tsv", "template.book", "-", "cancel.out.xlsx", "cancel.result.tsv")
        self.assertIn("FAIL\t10\tcancelled at run plan", out)
        self.assertFalse((self.dir / "cancel.out.xlsx").exists())

    def test_read_reports_shapes(self):
        grid = load("grids/11-3-1.json")
        shapes = {"作業標準": [{"name": "写真 1", "type": 13, "top": 300.0, "left": 96.0},
                           {"name": "矢印 2", "type": 1, "top": 450.5, "left": 30.25}]}
        write_utf16(self.dir / "shapes.book", grid_book_lines(grid, shapes))
        out = self.cscript("read", "shapes.book", "shapes.read.tsv")
        self.assert_finished(out)
        got = runner.parse_read_output(self.dir / "shapes.read.tsv")
        self.assertEqual(got["sheets"][0]["shapes"],
                         [{"index": 1, "name": "写真 1", "type": 13, "top": 300.0, "left": 96.0, "visible": True},
                          {"index": 2, "name": "矢印 2", "type": 1, "top": 450.5, "left": 30.25, "visible": True}])

    # ---------------------------------------------------------------- apply
    def apply(self, code: str, options: Options, name: str, extra_shapes=None):
        grid = load(f"grids/{code}.json")
        old = write_utf16(self.dir / f"{name}.old.book", grid_book_lines(grid, extra_shapes))
        if extra_shapes:
            for sh in grid["sheets"]:
                sh["shapes"] = [dict(s, index=i + 1, visible=True) for i, s in enumerate(extra_shapes.get(sh["name"], []))]
        plan = plan_transfer(book_from_dict(grid), template_sheet(), options)
        runner.write_plan(plan, self.dir / f"{name}.plan.tsv")
        out = self.cscript("apply", f"{name}.plan.tsv", "template.book", old.name,
                           f"{name}.out.xlsx", f"{name}.result.tsv")
        self.assert_finished(out)
        result = runner.parse_apply_result(self.dir / f"{name}.result.tsv")
        self.assertEqual(str(result.saved), f"{name}.out.xlsx")
        saved = parse_saved(self.dir / f"{name}.out.xlsx")
        return plan, result, saved

    def test_apply_vba_options_matches_vba_output(self):
        """Options.vba() で、VBA の実出力と同じシート(値・書体・結合・印刷範囲・改ページ・転記ログ)。"""
        for code in CODES:
            with self.subTest(code=code):
                plan, _, saved = self.apply(code, Options.vba(), f"vba-{code}")
                exp = load(f"expected/{code}.json")
                self.assertEqual([s["name"] for s in saved], ["転記結果", "転記ログ"])
                out, log = saved
                self.assertEqual(value_map(out), {k: _num(v) for k, v in exp["values"].items()})
                self.assertEqual(meiryo_fonts(out), exp["fonts"])
                self.assertEqual(sorted(out["merges"]), sorted(exp["merges"]))
                self.assertEqual(f"'転記結果'!{out['print_area']}", exp["print_area"])
                self.assertEqual(sorted(out["breaks"]), sorted(exp["row_breaks"]))
                self.assertEqual(log_rows(log), exp["log"])
                self.assertEqual(log["values"][(1, 6)], "処理日時")

    def test_apply_default_options_matches_replay(self):
        """既定(承認済みの直し D2・D5 あり)で、試験用の再現と同じシート。"""
        for code in CODES:
            with self.subTest(code=code):
                plan, _, saved = self.apply(code, Options(), f"def-{code}")
                replay = ReplaySheet(load("template.json")).apply(plan.ops)
                out, log = saved
                self.assertEqual(value_map(out), {k: _num(v) for k, v in replay.value_map().items()})
                self.assertEqual(meiryo_fonts(out), replay.meiryo_fonts())
                self.assertEqual(sorted(out["merges"]), sorted(list(m) for m in replay.merges))
                self.assertEqual(out["print_area"], replay.print_area)
                self.assertEqual(sorted(out["breaks"]), sorted(replay.row_breaks))
                self.assertEqual(log_rows(log), plan.log.rows())

    def test_apply_copies_photos_and_shapes(self):
        shapes = {"作業標準": [{"name": "写真 1", "type": 13, "top": 300.0, "left": 96.0},
                           {"name": "矢印 2", "type": 1, "top": 450.5, "left": 30.25}]}
        opts = Options(do_text=True, do_photo=True, do_shape=True)
        plan, result, saved = self.apply("11-3-1", opts, "shapes", shapes)
        shape_ops = [op for op in plan.ops if op["op"] == "shape"]
        self.assertEqual(len(shape_ops), 2)
        self.assertEqual(set(result.shapes.values()), {"ok"})
        self.assertEqual(result.shape_errors, {})
        out = saved[0]
        self.assertEqual(len(out["shapes"]), 2)
        for op, got in zip(shape_ops, out["shapes"]):
            self.assertEqual(got["top"], (op["page_row"] - 1) * 15 + op["top"])
            self.assertEqual(got["left"], op["left"])
        self.assertEqual(log_rows(saved[1]), plan.log.rows())

    # ---------------------------------------------------------------- 失敗の伝わり方
    def test_bad_plan_line_is_reported(self):
        write_utf16(self.dir / "bad.plan.tsv", ["names\t転記結果\t転記ログ\t作業標準", "frobnicate\t1"])
        out = self.cscript("apply", "bad.plan.tsv", "template.book", "-", "bad.out.xlsx", "bad.result.tsv")
        self.assertIn("FAIL\t7\tunknown plan line: frobnicate", out)

    def test_missing_template_sheet_is_reported(self):
        write_utf16(self.dir / "nosheet.plan.tsv", ["names\t転記結果\t転記ログ\t無いシート"])
        out = self.cscript("apply", "nosheet.plan.tsv", "template.book", "-", "ns.out.xlsx", "ns.result.tsv")
        self.assertIn("FAIL\t6\ttemplate sheet not found", out)

    def test_script_error_names_the_step(self):
        """途中のスクリプトエラーは、終了コード 9 と止まった段階で返る(結果なしの 0 で終わらない)。"""
        write_utf16(self.dir / "err.plan.tsv", ["names\t転記結果\t転記ログ\t作業標準", "write\tB7\tn\tnot-a-number\t0\t\t"])
        out = self.cscript("apply", "err.plan.tsv", "template.book", "-", "err.out.xlsx", "err.result.tsv")
        fail = [ln for ln in out.splitlines() if ln.startswith("FAIL")]
        self.assertEqual(len(fail), 1, out)
        self.assertRegex(fail[0], r"^FAIL\t9\tscript error at plan line 2 \(write\tB7")

    def test_refused_print_area_does_not_stop_the_transfer(self):
        """プリンターの無い PC で Excel が印刷範囲を断っても、転記は保存まで進み、注意として返る。"""
        write_utf16(self.dir / "pa.plan.tsv", ["names\t転記結果\t転記ログ\t作業標準", "printarea\tREFUSE",
                                               "write\tB7\ts\t7-1-2\t0\t\t"])
        out = self.cscript("apply", "pa.plan.tsv", "template.book", "-", "pa.out.xlsx", "pa.result.tsv")
        self.assert_finished(out)
        res = runner.parse_apply_result(self.dir / "pa.result.tsv")
        self.assertEqual(str(res.saved), "pa.out.xlsx")
        self.assertEqual(len(res.warnings), 1)
        self.assertTrue(res.warnings[0].startswith("printarea: 1004 "), res.warnings)
        self.assertEqual(parse_saved(self.dir / "pa.out.xlsx")[0]["values"][(7, 2)], "7-1-2")

    def test_missing_book_is_reported(self):
        out = self.cscript("read", "no-such.book", "x.tsv")
        self.assertIn("FAIL\t3\tfile not found: no-such.book", out)


if __name__ == "__main__":
    unittest.main()

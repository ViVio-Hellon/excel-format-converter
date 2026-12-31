"""いまの Python の答えを、Rust 版の見本(rs/tests/samples/*.json)に固める。

    env -i HOME=$HOME PATH=$PATH python3 tools/make_samples.py

中身: tenki(配置計画)・units(小さい関数)・bridge(受け渡しと時間)・http(画面と API の応答、残ったファイル)。
Rust 版の試験(rs/tests/parity_*.rs)が同じ入力を与え、同じ答えになることを確かめる。
見本は Python 版がある間に 1 度だけ作る。Rust と違ったときに、見本を直して合わせることはしない。
"""
from __future__ import annotations

import base64
import datetime
import json
import os
import random
import shutil
import subprocess
import sys
import tempfile
import time
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))
OUT = ROOT / "rs" / "tests" / "samples"
TODAY = datetime.date(2026, 10, 2)
CODES = ["7-1-2", "7-3-1-1", "11-3-1", "14-5", "9-1-1-3", "9-5", "切断機点検"]


def dump(name: str, data) -> None:
    OUT.mkdir(parents=True, exist_ok=True)
    (OUT / name).write_text(json.dumps(data, ensure_ascii=False, separators=(",", ":")) + "\n", encoding="utf-8")
    print(name, (OUT / name).stat().st_size)


# ------------------------------------------------------------------ 配置計画
def plan_answer(grid, template, opts, today=TODAY):
    from format_converter.excel_bridge import runner
    from format_converter.tenki.model import book_from_dict
    from format_converter.tenki.placer import TransferError, plan_transfer
    try:
        plan = plan_transfer(book_from_dict(grid), template, opts, today)
    except TransferError as exc:
        return {"error": str(exc)}
    return {"lines": runner.plan_lines(plan), "log": plan.log.rows(), "pages": plan.pages, "new_pages": plan.new_pages,
            "header": plan.header, "details": plan.details, "debug": plan.debug}


def opt_dict(o):
    return dict(o.__dict__)


def with_shapes(grid):
    g = json.loads(json.dumps(grid))
    for i, sh in enumerate(g["sheets"]):
        sh["shapes"] = [{"index": 1, "name": f"図 {i}", "type": 13, "top": 12.5, "left": 30.0},
                        {"index": 2, "name": "コメント 1", "type": 4, "top": 0, "left": 0},
                        {"index": 3, "name": "矢印\t2", "type": 1, "top": 450.1, "left": 1e-7},
                        {"index": 4, "name": "グループ 3", "type": 6, "top": 1234567.0, "left": 0.1},
                        {"index": 5, "name": "ほか", "type": 99, "top": 7, "left": 8.25}]
    return g


WORDS = ["分類ＮＯ", "分類Ｎ０  7-3-1-1", "区分", "工程", "作業名", "危険度レベル", "制定", "改定", "改 訂", "作業手順", "急所", "成否",
         "使用治工具", "判定基準", "異常処置", "備考", "ＮＯ", "組長", "オペレータ", "補助者", "担当A", "担当B", "急", "所",
         "H19年 9月 18日", "　　年　　月　　日", "2024/7/4", "9/18", "18年10月17日", "全 3ページ中 2ページ", "全２ページ中１", "手順1\n手順2",
         " 前後に空白　", "１２", "1,000", "-3", "改定:H20年1月2日", "制定　R3年5月", "タブ\t円\\", "注意", "\u00a0", "　", "",
         "作業手順(A)", "工程名", "NO", "品証"]


def random_grid(rng: random.Random):
    sheets = []
    for k in range(rng.randint(1, 3)):
        rows, cols = rng.randint(8, 26), rng.randint(6, 12)
        cells, merges, used = {}, [], set()
        # 見出しらしい行を置くと、明細まで進む
        if rng.random() < 0.8:
            r, c = rng.randint(3, 5), rng.randint(1, 3)
            for w in ["作業手順", "急所", "使用治工具", "判定基準", "異常処置", "備考"]:
                if rng.random() < 0.85:
                    cells[(r, min(c, cols))] = ["s", w]
                c += rng.randint(1, 2)
            if rng.random() < 0.4:
                cells[(r + 1, 2)] = ["s", "オペレータ"]
                cells[(r + 1, 3)] = ["s", "補助者"]
            n = 1
            for rr in range(r + 2, rows, rng.randint(1, 4)):
                cells[(rr, rng.choice([1, 1, 1, 2]))] = ["n", rng.choice([str(n), f"{n}.0", str(n)])]
                n += 1
        for _ in range(rng.randint(10, 60)):
            r, c = rng.randint(1, rows), rng.randint(1, cols)
            kind = rng.choice("sssssnndbe")
            text = {"s": rng.choice(WORDS), "n": rng.choice(["1", "2.5", "0", "-1", "3.0", "1E+20", "12"]), "d": "2024/7/4",
                    "b": rng.choice(["True", "False"]), "e": ""}[kind]
            cells.setdefault((r, c), [kind, text])
        for _ in range(rng.randint(0, 8)):
            r, c = rng.randint(1, rows), rng.randint(1, cols)
            r2, c2 = r + rng.randint(0, 3), c + rng.randint(0, 2)
            area = {(a, b) for a in range(r, r2 + 1) for b in range(c, c2 + 1)}
            if len(area) < 2 or area & used:
                continue
            used |= area
            merges.append([r, c, r2, c2])
            for p in area - {(r, c)}:
                if p in cells:
                    cells[p] = ["e", ""]
        out = [[r, c, k2, t, rng.choice([True, False, False, None]), rng.choice(["000000", "FF0000", None])]
               for (r, c), (k2, t) in sorted(cells.items())]
        sheets.append({"name": rng.choice(["作業標準", "作業標準２", "RA", "表紙", "手順"]) + str(k), "visible": rng.random() < 0.9,
                       "used": [1, 1, rows, cols], "merges": merges, "cells": out, "shapes": []})
    return {"source": "x.xls", "sheets": sheets}


def make_tenki():
    from format_converter import config
    from format_converter.excel_bridge import runner
    from format_converter.tenki.rules import Options
    tpl = runner.read_template(config.BUNDLED_TEMPLATE)
    books = []
    for code in CODES:
        grid = json.loads((ROOT / "tests" / "golden" / "grids" / f"{code}.json").read_text(encoding="utf-8"))
        for shapes, o in [(False, Options()), (False, Options.vba()), (False, Options(pitch=1)),
                          (True, Options(do_photo=True, do_shape=True, pitch=7)),
                          (True, Options(do_text=False, do_photo=True, pitch=3))]:
            books.append({"grid": code, "shapes": shapes, "options": opt_dict(o),
                          "want": plan_answer(with_shapes(grid) if shapes else grid, tpl, o)})
    rng = random.Random(20261231)
    fuzz = []
    for i in range(160):
        grid = random_grid(rng)
        o = Options(do_photo=rng.random() < .3, do_shape=rng.random() < .3, pitch=rng.randint(1, 7),
                    keep_system_log=rng.random() < .5)
        fuzz.append({"grid": grid, "options": opt_dict(o), "want": plan_answer(grid, tpl, o)})
    bad = Options(pitch=9), Options(do_text=False), Options()
    empty = {"source": "x", "sheets": []}
    from format_converter.tenki.model import sheet_from_dict
    blank = sheet_from_dict({"name": "作業標準", "visible": True, "used": [1, 1, 1, 1], "cells": []})
    errors = [plan_answer(empty, tpl, o) for o in bad]
    errors.append(plan_answer(json.loads((ROOT / "tests/golden/grids/14-5.json").read_text(encoding="utf-8")), blank, Options()))
    dump("tenki.json", {"today": TODAY.isoformat(), "books": books, "errors": errors})
    dump("tenki_fuzz.json", {"today": TODAY.isoformat(), "cases": fuzz})
    print("fuzz: 失敗", sum("error" in c["want"] for c in fuzz), "明細", sum(len(c["want"].get("details", [])) for c in fuzz),
          "AB", sum(any("AB" in (r[1] or "") for r in c["want"].get("log", [])) for c in fuzz))


# ------------------------------------------------------------------ 小さい関数
def make_units():
    from format_converter import service, timing, trace
    from format_converter.excel_bridge import runner
    from format_converter.presenters import jobs_view, log_view
    from format_converter.tenki import finder, placer, rules, vbafunc, wareki
    from tests.test_rules_units import WarekiTest
    texts = [c[0] for c in WarekiTest.CASES] + WORDS + [
        "1.5", "+1", "1e3", "1E+3", ".5", "5.", "1.2.3", "٣", "१२", "－５", "2024-07-04 10:20", "2024/13/1", "2024/2/30", "2/29", "13/1",
        "99/9/9", "H2.5年1月1日", "H3.5年1月1日", "Ｈ19年9月18日", "2007年 9 月 日", "年月日", "H年1月1日", "abc年1月1日", "1年2月3日 4月5日",
        "100年1月1日", "0100年1月1日", "平成元年1月1日", "2007年9月18", "日2007年9月1", "2024/7/4 9:05", "1,2,3", "  ", "\u3000１\u3000", "1 2",
        "No.1", "-", "+", "e5", "1e", "\t5", "5\n", "２０２４／７／４", "2024/７/４"]
    out = {"today": TODAY.isoformat(), "text": []}
    for t in texts:
        row = {"in": t, "normalize": vbafunc.normalize_for_match(t), "trim": vbafunc.trim(t), "zen": vbafunc.zen_digits_to_han(t),
               "is_numeric": vbafunc.is_numeric(t), "seireki": list(wareki.convert_to_seireki(t, TODAY)),
               "label": finder.is_label_like(t), "blank_date": finder.is_blank_date_placeholder(t), "esc": runner.esc(t),
               "unesc": runner.unesc(t), "step_title": jobs_view.step_title(t)}
        d = vbafunc._parse_date(t, TODAY)
        row["date"] = d.isoformat() if d else None
        row["number"] = vbafunc.to_number(t) if row["is_numeric"] else None
        out["text"].append(row)
    out["step_title"] = [[t, jobs_view.step_title(t)] for t in
                         ["旧書式ブックを読み取っています", "Excel を閉じています(読み取り)", "保存しています", "シート 1/3 を読み取っています",
                          "転記先を決めています...", "終わりました", "取り込み中", "を実行中…", "", "中断しています"]]
    out["unesc"] = [[t, runner.unesc(t)] for t in ["a\\tb", "\\\\t", "\\x", "\\", "\\n\\r\\\\", "日\\n本"]]
    out["col"] = [[n, placer.col_letter(n)] for n in (1, 26, 27, 52, 703)]
    out["seconds"] = [[x, timing.seconds_text(x)] for x in (0, 0.04, 0.05, 0.15, 0.25, 59.94, 59.96, 60, 65.25, 3661.5)]
    out["excluded"] = [[n, rules.sheet_excluded(n)] for n in ("RA", "RA-01", "ＲＡ", "表紙", "目次2", "作業標準", "改訂履歴 ", "ra")]
    out["stem"] = [[n, service.output_path(Path(n), Path("/nowhere"), datetime.datetime(2026, 10, 2, 9, 5, 7)).name]
                   for n in ("a/7-1-2.xls", "a.b.xlsx", "x:y?.xls", ".xls", "名前.", "名 前.XLS")]
    out["screen"] = [[p, log_view.screen_of(p)] for p in
                     ("", "/", "/settings", "/api/settings/save", "/api/log/events?x=1", "/convert", "/api/convert/start", "/listing", "/list/1")]
    out["clean_path"] = [[p, trace.clean_path(p)] for p in ("/a?t=1", "/a?t=1&x=2", "/a?x=2&t=1&y=", "/a?", "/a", "")]
    out["summarize"] = [[v, trace.summarize(v)] for v in
                        ({"token": "x", "a": [1, 2, [3, [4]]], "long": "あ" * 401, "u": "http://h/?t=abc#x"},
                         list(range(21)), {str(i): i for i in range(45)}, [1.5, None, True], "x" * 400)]
    dump("units.json", out)


# ------------------------------------------------------------------ 受け渡しと時間
def make_bridge():
    from format_converter import config, timing
    from format_converter.excel_bridge import runner
    out = {}
    runs = []
    steps_ok = [("start read", 10.0), ("start excel", 10.5), ("open x.xls", 12.0), ("create book.tsv", 13.25), ("read sheet 1/3", 13.5),
                ("read sheet 1/3", 14.0), ("skip sheet 2/3", 15.0), ("read sheet 3/3", 15.0), ("stop excel", 16.0), ("done", 16.5)]
    steps_ap = [("start apply", 86390.0), ("start excel", 86391.0), ("read plan", 86399.5), ("open 原紙", 1.0), ("open 旧", 2.0),
                ("copy template", 3.0), ("run plan", 4.0), ("plan 100/200", 5.0), ("plan 200/200", 6.0), ("save x", 7.0), ("odd step", 8.0),
                ("stop excel", 9.0)]
    for phase, steps, wall, names in (("read", steps_ok, 8.0, {1: "作業標準", 3: "RA"}), ("apply", steps_ap, 20.0, None),
                                      ("read", steps_ok[:3], 1.0, None), ("read", [], 0.5, None)):
        ro = runner.RunOutput(0, "", "", [runner.BridgeStep(n, t, 0.0) for n, t in steps], wall)
        rows = timing.bridge_rows(ro.durations(), wall, phase, names)
        t = timing.Timings()
        t.rows = rows
        runs.append({"phase": phase, "steps": steps, "wall": wall, "names": names or {}, "durations": ro.durations(),
                     "rows": [[r.column, r.label, r.sec] for r in rows], "list": t.to_list()})
    out["runs"] = runs
    out["diagnosis"] = []
    for rc, so, se in ((0, "", ""), (9, "step\tstart read\t1\nstep\tread sheet 1\t2", "script error at x"),
                       (5, "step\topen C:\\x.xls\t1.5\nexcel\t123\nほかの行\n\n", "  \n"), (1, "だめ", "あ" * 900)):
        out["diagnosis"].append({"rc": rc, "stdout": so, "stderr": se, "want": runner.RunOutput(rc, so, se).diagnosis()})
    # CSV
    with tempfile.TemporaryDirectory() as tmp:
        t = timing.Timings(started=datetime.datetime(2026, 10, 2, 9, 5, 7).timestamp())
        t.rows = [timing.Row(c, l, s) for c, l, s in runs[0]["rows"]]
        t.finished = t.started + 65.25
        t.sheets_read, t.sheets_skipped, t.cells_read = 2, 1, 345
        timing.write_csv(Path(tmp), t, outcome="成功", source='7-1-2_"押し",加工.xls', old_pages=3, new_pages=4, shapes=5, version="9.9.9")
        p = timing.write_csv(Path(tmp), t, outcome="失敗", source="x.xls", version="9.9.9")
        out["csv"] = {"name": p.name.replace(__import__("format_converter.trace", fromlist=["x"]).pc_name(), "{PC}"),
                      "b64": base64.b64encode(p.read_bytes()).decode()}
    # 原紙の読み取り
    def cells(sh):
        return [[r, c, x.kind, x.text] for (r, c), x in sorted(sh.cells.items())] + [["used", *sh.used]]
    out["template"] = cells(runner.read_template(config.BUNDLED_TEMPLATE))
    out["bad_templates"] = []
    with tempfile.TemporaryDirectory() as tmp:
        tmp = Path(tmp)
        (tmp / "壊れ.xlsx").write_bytes(b"not a zip")
        with zipfile.ZipFile(ROOT / "templates_xlsx" / "原紙_作業標準.xlsx") as zin:
            def variant(name, edit):
                with zipfile.ZipFile(tmp / name, "w", zipfile.ZIP_DEFLATED) as zout:
                    for i in zin.namelist():
                        zout.writestr(i, edit(i, zin.read(i)))
            variant("別シート.xlsx", lambda n, b: b.replace("作業標準".encode(), "別の名前".encode()) if n == "xl/workbook.xml" else b)
            variant("ラベル違い.xlsx", lambda n, b: b.replace("区分".encode(), "区切".encode()) if n == "xl/sharedStrings.xml" else b)
        from format_converter.presenters.settings import template_problems
        for name in ("無い.xlsx", "壊れ.xlsx", "別シート.xlsx", "ラベル違い.xlsx"):
            p = tmp / name
            out["bad_templates"].append({"name": name, "b64": base64.b64encode(p.read_bytes()).decode() if p.exists() else None,
                                         "want": [x.replace(str(tmp), "{DIR}") for x in template_problems(p)]})
    out["read_options"] = runner.read_option_lines()
    dump("bridge.json", out)


# ------------------------------------------------------------------ 画面と API
def make_http():
    tmp = Path(tempfile.mkdtemp(prefix="fc_samples_"))
    clean = {k: v for k, v in os.environ.items() if not k.startswith("FORMAT_CONVERTER_")}
    env = dict(clean, SAMPLE_ROOT=str(tmp), TZ="Asia/Tokyo", COMPUTERNAME="TESTPC", USERNAME="tester",
               FORMAT_CONVERTER_LOCAL_DIR=str(tmp / "local"), FAKE_EXCEL_DELAY="0",
               PATH=str(ROOT / "tests" / "fake_cscript") + os.pathsep + os.environ["PATH"])
    env.pop("XDG_DATA_HOME", None)
    try:
        subprocess.run([sys.executable, str(Path(__file__).resolve()), "--http-child"], cwd=ROOT, env=env, check=True)
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


def http_child():
    tmp = Path(os.environ["SAMPLE_ROOT"])
    scenario = json.loads((ROOT / "rs" / "tests" / "samples" / "http_scenario.json").read_text(encoding="utf-8"))
    day = f"{datetime.date.today():%Y%m%d}"

    def fill(v):
        if isinstance(v, str):
            return v.replace("{ROOT}", str(tmp)).replace("{APP}", str(ROOT)).replace("{TODAY}", day)
        if isinstance(v, list):
            return [fill(x) for x in v]
        if isinstance(v, dict):
            return {fill(k): fill(x) for k, x in v.items()}
        return v

    def write(f):
        p = Path(fill(f["path"]))
        p.parent.mkdir(parents=True, exist_ok=True)
        if "copy" in f:
            p.write_bytes(Path(fill(f["copy"])).read_bytes())
        else:
            p.write_text(fill(f.get("text", "")), encoding="utf-8")
        if "mtime" in f:
            os.utime(p, (f["mtime"], f["mtime"]))

    for f in scenario["files"]:
        write(f)
    from format_converter import jobs, trace
    from app import create_app
    app = create_app("main", token="test-token-abc123", port=8753)
    app.config["READY"] = True
    app.config["STAGE"], app.config["STAGE_KEY"] = "起動完了", "done"
    c = app.test_client()

    def back(s: str) -> str:
        for a, b in ((str(tmp), "{ROOT}"), (str(ROOT), "{APP}"), (day, "{TODAY}")):
            s = s.replace(a, b)
        return s
    answers = []
    for step in scenario["steps"]:
        if "write" in step:
            write(step["write"])
            continue
        if step.get("wait") == "job":
            while jobs.get_registry().running() is not None:
                time.sleep(0.02)
            continue
        if "wait" in step:
            time.sleep(step["wait"])
            continue
        headers = {k: v for k, v in step.get("headers", {"X-Tool-Token": "test-token-abc123"}).items()}
        kw = {"headers": headers, "method": step.get("method", "GET")}
        if "json" in step:
            kw["json"] = fill(step["json"])
        if "body" in step:
            kw["data"] = step["body"]
        if "form" in step:
            import io
            kw["data"] = {k: ((io.BytesIO(Path(fill(v["file"])).read_bytes()), v["name"]) if isinstance(v, dict) else v)
                          for k, v in step["form"].items()}
            kw["content_type"] = "multipart/form-data"
        from urllib.parse import quote
        r = c.open(quote(fill(step["url"]), safe="/?&=%"), **kw)
        answers.append({"status": r.status_code,
                        "headers": {k: r.headers.get(k) for k in ("Content-Type", "Cache-Control", "Location", "Pragma", "Expires",
                                                                  "X-Content-Type-Options", "X-Frame-Options", "Referrer-Policy")},
                        "body": back(r.get_data(as_text=True)) if not step["url"].startswith("/static/") else ""})
    left = {}
    for p in sorted(tmp.rglob("*")):
        rel = back(str(p.relative_to(tmp)))
        if p.is_file() and p.suffix != ".log" and "uploads" not in rel:
            raw = p.read_bytes()
            for enc in ("utf-16" if raw[:2] == b"\xff\xfe" else "utf-8", None):
                try:
                    left[rel] = back(raw.decode(enc)) if enc else base64.b64encode(raw).decode()
                    break
                except UnicodeDecodeError:
                    continue
    dump("http.json", {"answers": answers, "files": left})
    bad = [(s["url"], a["status"]) for s, a in zip([s for s in scenario["steps"] if "url" in s], answers)]
    print(bad)


if __name__ == "__main__":
    if "--http-child" in sys.argv:
        http_child()
    else:
        os.environ.setdefault("FORMAT_CONVERTER_LOCAL_DIR", tempfile.mkdtemp(prefix="fc_samples_local_"))
        if "--http" in sys.argv:
            sys.exit(make_http())
        make_tenki()
        make_units()
        make_bridge()
        make_http()

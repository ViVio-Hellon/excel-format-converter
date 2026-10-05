"""試験用の起動口: Excel の代わりに golden の格子を使ってアプリを動かす(開発用)。

Excel の入っていない開発環境で、画面の操作を最後(結果・転記ログ・出力ファイル)まで
通すためのもの。**配布物では使わない。**

    python3 tests/e2e/fake_excel_server.py            # start_app.py --no-browser と同じに起動

差し替えるのは Excel を動かす2か所だけ(`excel_bridge.runner`):
- read_book: ファイル名に分類No(7-1-2 / 7-3-1-1 / 11-3-1 / 14-5)が入っていれば
  tests/golden/grids の格子を返す。入っていなければ「開けません」。名前に noscript が入っていれば、
  本物の read_book に「cscript が何も動かさず終了コード 0 で終わった」を渡す(画面に出る手がかりを見る)
- apply_plan: 配置計画を原紙の模型に当て(tests/sheet_replay.py)、値だけの .xlsx を保存する。
  写真・図は全部「成功」とする
環境変数 FAKE_EXCEL_DELAY(秒)で、それぞれに待ち時間を入れられる(進み具合の表示を見るため)。
"""
from __future__ import annotations

import os
import sys
import time
from pathlib import Path

ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(ROOT))
sys.path.insert(0, str(ROOT / "vendor"))

from format_converter.excel_bridge import runner            # noqa: E402
from format_converter.tenki.model import book_from_dict      # noqa: E402
# tests パッケージを import すると単体試験の隔離(設定の置き場所の差し替え)まで動くので、
# sheet_replay.py だけをファイルから読む
import importlib.util                                         # noqa: E402
_spec = importlib.util.spec_from_file_location("sheet_replay", ROOT / "tests" / "sheet_replay.py")
_sr = importlib.util.module_from_spec(_spec)
_spec.loader.exec_module(_sr)
ReplaySheet, load, parse = _sr.ReplaySheet, _sr.load, _sr.parse

CODES = ("7-3-1-1", "11-3-1", "7-1-2", "14-5")
DELAY = float(os.environ.get("FAKE_EXCEL_DELAY", "0.5"))


_REAL_READ_BOOK = runner.read_book
NO_SCRIPT_STDERR = "入力エラー: 拡張子 \".vbs\" のスクリプト エンジンがありません。"


def fake_read_book(path: Path, **_kw):
    time.sleep(DELAY)
    if "noscript" in Path(path).name:
        from unittest import mock
        done = mock.Mock(returncode=0, stdout=b"", stderr=NO_SCRIPT_STDERR.encode("cp932"))
        with mock.patch.object(runner, "cscript_path", return_value="cscript.exe"), \
                mock.patch.object(runner.subprocess, "run", return_value=done):
            return _REAL_READ_BOOK(Path(path))
    if not Path(path).is_file():
        raise runner.BridgeError(f"アクセス許可がないか、ファイルが存在しないため参照できません。\n{path}")
    for code in CODES:
        if code in Path(path).name:
            return book_from_dict(load(f"grids/{code}.json"))
    raise runner.BridgeError("旧書式ブックの読み取りに失敗しました(終了コード 5)。ブックを開けませんでした。"
                             "(試験: 分類No の入っていないファイル名)")


def fake_apply_plan(plan, template, old_book, out_path: Path, **_kw):
    import xlsx_writer
    time.sleep(DELAY)
    sheet = ReplaySheet(load("template.json")).apply(plan.ops)
    cells = {parse(a): v for a, v in sheet.value_map().items()}
    max_r = max(r for r, _ in cells) if cells else 1
    max_c = max(c for _, c in cells) if cells else 1
    rows = [tuple(cells.get((r, c)) for c in range(1, max_c + 1)) for r in range(2, max_r + 1)]
    header = [str(cells.get((1, c)) or f"列{c}") for c in range(1, max_c + 1)]
    log_rows = [tuple(r) for r in plan.log.rows()]
    out_path.parent.mkdir(parents=True, exist_ok=True)
    xlsx_writer.write_xlsx([{"name": "転記結果", "columns": header, "rows": rows},
                            {"name": "転記ログ", "columns": ["旧書式ページ", "項目名", "結果", "旧書式の検出位置", "新書式の配置行"],
                             "rows": log_rows}], str(out_path))
    shapes = {op["ref"]: "ok" for op in plan.ops if op["op"] == "shape"}
    return runner.ApplyResult(saved=out_path, shapes=shapes)


runner.read_book = fake_read_book
runner.apply_plan = fake_apply_plan

if __name__ == "__main__":
    os.chdir(ROOT)
    import start_app
    sys.exit(start_app.main(["--no-browser", *sys.argv[1:]]))

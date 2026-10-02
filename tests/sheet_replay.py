"""試験用: 配置計画を原紙の模型に当てて、Excel ブリッジが作るはずのシートを再現する。

Excel の挙動のうち出力を左右するものだけを持つ:
- 30行目以降の削除で印刷範囲が B1:Q29 に縮む / 改ページ 52 が消える
- ページ追加は原紙 30〜52 行(値・書体・表示形式・結合)の複製と、先頭行の前の改ページ
- Range.Value に文字列を入れると、数字だけなら数値になる(表示形式 @ のセルを除く)
- 結合セルへの書き込みは左上へ。Font の太字・色が null なら変えない
"""
from __future__ import annotations

import json
import re
from pathlib import Path

GOLDEN = Path(__file__).resolve().parent / "golden"
_ADDR = re.compile(r"([A-Z]+)(\d+)")


def parse(addr: str) -> tuple[int, int]:
    m = _ADDR.fullmatch(addr)
    col = 0
    for ch in m.group(1):
        col = col * 26 + ord(ch) - 64
    return int(m.group(2)), col


def addr(r: int, c: int) -> str:
    s, n = "", c
    while n:
        n, rem = divmod(n - 1, 26)
        s = chr(65 + rem) + s
    return f"{s}{r}"


def load(name: str):
    return json.loads((GOLDEN / name).read_text(encoding="utf-8"))


class ReplaySheet:
    def __init__(self, template: dict):
        self.tpl = {(c["r"], c["c"]): c for c in template["cells"]}
        self.tpl_merges = [tuple(m) for m in template["merges"]]
        self.values: dict[tuple[int, int], object] = {}
        self.fonts: dict[tuple[int, int], dict] = {}
        self.formats: dict[tuple[int, int], str] = {}
        for k, c in self.tpl.items():
            if c["v"] is not None:
                self.values[k] = c["v"]
            self.fonts[k] = dict(c["font"])
            self.formats[k] = c["fmt"]
        self.merges = list(self.tpl_merges)
        self.row_breaks = list(template["row_breaks"])
        self.print_area = template["print_area"].split("!")[1]
        self.max_row = template["max_row"]

    # --- 構造
    def _delete_rows_from(self, r0: int) -> None:
        for d in (self.values, self.fonts, self.formats):
            for k in [k for k in d if k[0] >= r0]:
                del d[k]
        self.merges = [m for m in self.merges if m[2] < r0]
        self.row_breaks = [b for b in self.row_breaks if b < r0 - 1 or b == r0 - 1]
        m = re.fullmatch(r"\$B\$1:\$Q\$(\d+)", self.print_area)
        if m and int(m.group(1)) >= r0:
            self.print_area = f"$B$1:$Q${r0 - 1}"
        self.max_row = r0 - 1

    def _clear(self, rows) -> None:
        if not rows:
            return
        for k in [k for k in self.values if rows[0] <= k[0] <= rows[1]]:
            del self.values[k]

    def _copy_template_block(self, top: int) -> None:
        for (r, c), cell in self.tpl.items():
            if 30 <= r <= 52:
                k = (r - 30 + top, c)
                if cell["v"] is not None:
                    self.values[k] = cell["v"]
                self.fonts[k] = dict(cell["font"])
                self.formats[k] = cell["fmt"]
        for m in self.tpl_merges:
            if 30 <= m[0] <= 52:
                self.merges.append((m[0] - 30 + top, m[1], m[2] - 30 + top, m[3]))
        if top - 1 not in self.row_breaks:
            self.row_breaks.append(top - 1)
        self.max_row = max(self.max_row, top + 22)

    def _merge_of(self, r: int, c: int):
        for m in self.merges:
            if m[0] <= r <= m[2] and m[1] <= c <= m[3]:
                return m
        return None

    def _write(self, a: str, value, font) -> None:
        r, c = parse(a)
        m = self._merge_of(r, c)
        if m:
            r, c = m[0], m[1]
        if isinstance(value, str) and self.formats.get((r, c)) != "@" and re.fullmatch(r"[+-]?\d+", value.strip()):
            value = int(value.strip())
        if value is None or value == "":
            self.values.pop((r, c), None)
        else:
            self.values[(r, c)] = value
        if font:
            f = self.fonts.setdefault((r, c), {"name": None, "bold": False, "color": None})
            f["name"] = font["name"]
            if font["bold"] is not None:
                f["bold"] = font["bold"]
            if font["color"] is not None:
                f["color"] = font["color"]

    def _range(self, rg: str):
        a, b = rg.split(":")
        (r1, c1), (r2, c2) = parse(a), parse(b)
        return (r1, c1, r2, c2)

    def apply(self, ops: list[dict]) -> "ReplaySheet":
        for op in ops:
            kind = op["op"]
            if kind == "start":
                self._delete_rows_from(op["delete_from_row"])
                self._clear(op["clear"])
            elif kind == "add_page":
                self._copy_template_block(op["top"])
                self._clear(op["clear"])
            elif kind == "write":
                self._write(op["cell"], op["value"], op["font"])
            elif kind == "unmerge":
                rg = self._range(op["range"])
                if rg in self.merges:
                    self.merges.remove(rg)
            elif kind == "merge":
                rg = self._range(op["range"])
                if not any(self._merge_of(rg[0], c) for c in range(rg[1], rg[3] + 1)):
                    self.merges.append(rg)
            elif kind == "print_area":
                self.print_area = op["range"]
            elif kind == "page_number":
                self._write(op["cell"], op["value"], None)
            elif kind in ("shape", "log"):
                pass
            else:
                raise ValueError(kind)
        return self

    # --- 比べやすい形
    def value_map(self) -> dict[str, object]:
        return {addr(*k): v for k, v in self.values.items()}

    def meiryo_fonts(self) -> dict[str, dict]:
        return {addr(*k): f for k, f in self.fonts.items() if f.get("name") == "Meiryo UI"}

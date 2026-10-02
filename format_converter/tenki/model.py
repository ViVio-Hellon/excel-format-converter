"""旧書式ブックの格子(VBA が Range 越しに見ていたもの)。

Excel ブリッジの read が返す JSON をそのまま受ける。形:

    {"source": "7-1-2.xls",
     "sheets": [{"name": "作業標準１", "visible": true, "used": [r1, c1, r2, c2],
                 "merges": [[r1, c1, r2, c2], ...],
                 "cells": [[row, col, kind, text, bold, color], ...],
                 "shapes": [{"index": 1, "name": "Picture 3", "type": 13, "top": 12.5,
                             "left": 30.0, "visible": true}, ...]}]}

- kind: "s" 文字 / "n" 数値 / "d" 日付 / "b" 真偽 / "e" 値なし(書式だけ)
- text: VBA の CStr(Range.Value)。日付は "yyyy/mm/dd"(日本語環境)
- bold: True/False、セル内で混在なら None(VBA の Font.Bold が Null)
- color: "RRGGBB"、混在なら None(Font.Color が Null)。自動は "000000"
- 結合範囲の左上以外のセルは kind="e"(VBA から見て Empty)
"""
from __future__ import annotations

from dataclasses import dataclass, field
from typing import Any, Optional

Area = tuple[int, int, int, int]   # r1, c1, r2, c2(1始まり・両端含む)


@dataclass(frozen=True)
class Cell:
    kind: str
    text: str
    bold: Optional[bool]
    color: Optional[str]

    @property
    def is_empty(self) -> bool:
        """VBA IsEmpty(Range.Value)。"""
        return self.kind == "e"


EMPTY = Cell("e", "", False, "000000")


@dataclass(frozen=True)
class Shape:
    index: int
    name: str
    type: int
    top: float
    left: float
    visible: bool = True


@dataclass
class Sheet:
    name: str
    visible: bool
    used: Area
    cells: dict[tuple[int, int], Cell] = field(default_factory=dict)
    merges: list[Area] = field(default_factory=list)
    shapes: list[Shape] = field(default_factory=list)
    _merge_of: dict[tuple[int, int], Area] = field(default_factory=dict, repr=False)

    def __post_init__(self) -> None:
        for a in self.merges:
            for r in range(a[0], a[2] + 1):
                for c in range(a[1], a[3] + 1):
                    self._merge_of[(r, c)] = a

    # --- セル ---------------------------------------------------------
    def cell(self, r: int, c: int) -> Cell:
        return self.cells.get((r, c), EMPTY)

    def is_empty(self, r: int, c: int) -> bool:
        return self.cell(r, c).is_empty

    def text(self, r: int, c: int) -> str:
        """CStr(Cells(r, c).Value)。"""
        return self.cell(r, c).text

    # --- 結合 ---------------------------------------------------------
    def is_merged(self, r: int, c: int) -> bool:
        return (r, c) in self._merge_of

    def merge_area(self, r: int, c: int) -> Area:
        return self._merge_of.get((r, c), (r, c, r, c))

    def top_left(self, r: int, c: int) -> tuple[int, int]:
        a = self.merge_area(r, c)
        return a[0], a[1]

    # --- UsedRange ----------------------------------------------------
    @property
    def used_last_row(self) -> int:
        return self.used[2]

    @property
    def used_last_col(self) -> int:
        return self.used[3]

    def has_values(self) -> bool:
        return any(not x.is_empty for x in self.cells.values())

    def column_last_row(self, c: int) -> int:
        """Cells(Rows.Count, c).End(xlUp).Row。列が空なら 1。"""
        rows = [r for (r, cc), x in self.cells.items() if cc == c and not x.is_empty]
        return max(rows) if rows else 1


@dataclass
class Book:
    source: str
    sheets: list[Sheet]


def sheet_from_dict(d: dict[str, Any]) -> Sheet:
    cells = {}
    for row in d.get("cells", []):
        r, c, kind, text, bold, color = row
        cells[(int(r), int(c))] = Cell(kind, text or "", bold, color)
    shapes = [Shape(int(s.get("index", i + 1)), s.get("name", ""), int(s.get("type", 0)),
                    float(s.get("top", 0.0)), float(s.get("left", 0.0)), bool(s.get("visible", True)))
              for i, s in enumerate(d.get("shapes", []))]
    return Sheet(name=d["name"], visible=bool(d.get("visible", True)), used=tuple(d.get("used", (1, 1, 1, 1))),
                 cells=cells, merges=[tuple(m) for m in d.get("merges", [])], shapes=shapes)


def book_from_dict(d: dict[str, Any]) -> Book:
    return Book(source=d.get("source", ""), sheets=[sheet_from_dict(s) for s in d["sheets"]])

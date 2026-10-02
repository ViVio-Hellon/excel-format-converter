"""転記ログ(InitLogSheet / WriteLog)。

VBA の WriteLog は「A 列の最終行の次の行」に書く。ページ追加の「(システム)」行は
A 列(旧書式ページ)を空にするので、VBA では次の行に上書きされて残らない(R11)。
keep_system_rows=True(承認済みの直し D5)ならその行を残す。
"""
from __future__ import annotations

from dataclasses import dataclass, field
from typing import Optional

HEADER = ("旧書式ページ", "項目名", "結果", "旧書式の検出位置", "新書式の配置行", "処理日時")


@dataclass
class LogEvent:
    page: int            # 0 = システム行(A 列を空にする)
    name: str
    result: str
    position: str
    placed_row: int
    shape_ref: Optional[int] = None   # 図形の複製結果が Excel 側で決まる行


@dataclass
class LogBook:
    keep_system_rows: bool = False
    events: list[LogEvent] = field(default_factory=list)

    def write(self, page: int, name: str, result: str, position: str = "", placed_row: int = 0,
              shape_ref: Optional[int] = None) -> None:
        self.events.append(LogEvent(page, name, result, position, placed_row, shape_ref))

    def rows(self, shape_results: Optional[dict[int, str]] = None) -> list[list[Optional[str]]]:
        """シートに残る行(見出しを除く5列)。処理日時は書き出す側で足す。

        shape_results は {shape_ref: 結果の文言}。無い図形は計画どおり成功として扱う。
        """
        sheet: list[list[Optional[str]]] = [list(HEADER[:5])]
        for ev in self.events:
            result = ev.result
            if ev.shape_ref is not None and shape_results and ev.shape_ref in shape_results:
                result = shape_results[ev.shape_ref]
            if self.keep_system_rows:
                r = len(sheet)
            else:
                r = max(i for i, row in enumerate(sheet) if row[0] not in (None, "")) + 1
            while len(sheet) <= r:
                sheet.append([None] * 5)
            row = sheet[r]
            if ev.page > 0:
                row[0] = f"{ev.page}枚目"
            row[1] = ev.name
            row[2] = result
            row[3] = ev.position or None
            if ev.placed_row > 0:
                row[4] = f"{ev.placed_row}行目"
        return sheet[1:]

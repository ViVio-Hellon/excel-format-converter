"""golden テストの材料を JSON に書き出す(解析用。xlrd / openpyxl を使う)。

    python3 analysis/make_fixtures.py

出力(tests/golden/):
  grids/<分類No>.json   旧書式ブックの格子。Excel ブリッジ(read)が返すものと同じ形
  template.json         原紙「作業標準」の格子(値・結合・太字・色・表示形式 @)
  expected/<分類No>.json VBA 実出力(転記結果の全セル値・Meiryo UI のセルの書体・結合・印刷範囲・改ページ・転記ログ)
  predicted/<名前>.json  VBA 実出力がまだ無い旧書式(EXTRA)について、VBA の手順を写した試算(vba_sim)の
                         書き込み・転記ログ・新ページ数。VBA 実出力が届いたら expected に移す

テスト本体は標準ライブラリだけで動く(この JSON だけを読む)。
"""
import datetime, json, sys
from pathlib import Path
import xlrd, openpyxl

HERE = Path(__file__).resolve().parent
FX = HERE / "fixtures"
OUT = HERE.parent / "tests" / "golden"
CODES = ("7-1-2", "7-3-1-1", "11-3-1", "14-5")
# VBA 実出力がまだ無い旧書式(2026-10-13 受領)。「切断機点検」は受け取ったファイル名が読めなかったので、作業名から
EXTRA = ("9-1-1-3", "9-5", "切断機点検")


def cstr(v, t, datemode):
    """VBA CStr(Range.Value) を日本語環境の結果に合わせて文字にする。"""
    if t == 1: return v
    if t == 2: return str(int(v)) if v == int(v) else repr(v)
    if t == 3:
        d = xlrd.xldate_as_datetime(v, datemode)
        return d.strftime("%Y/%m/%d") if d.time() == datetime.time(0) else d.strftime("%Y/%m/%d %H:%M:%S")
    if t == 4: return "True" if v else "False"
    return ""


def hexcolor(rgb):
    return "%02X%02X%02X" % rgb if rgb else "000000"


def xls_grid(path):
    bk = xlrd.open_workbook(str(path), formatting_info=True)
    sheets = []
    for sh in bk.sheets():
        cells = []
        rows = []; cols = []
        hidden = set()
        for (rlo, rhi, clo, chi) in sh.merged_cells:
            for r in range(rlo, rhi):
                for c in range(clo, chi):
                    if (r, c) != (rlo, clo): hidden.add((r, c))
        for r in range(sh.nrows):
            for c in range(sh.ncols):
                t = sh.cell_type(r, c)
                if t == 0: continue
                rows.append(r + 1); cols.append(c + 1)
                xf = bk.xf_list[sh.cell_xf_index(r, c)]
                f0 = bk.font_list[xf.font_index]
                fonts = [f0] + [bk.font_list[fi] for (_, fi) in sh.rich_text_runlist_map.get((r, c), [])]
                bold = bool(f0.bold) if len({x.bold for x in fonts}) == 1 else None
                color = hexcolor(bk.colour_map.get(f0.colour_index)) if len({x.colour_index for x in fonts}) == 1 else None
                v = sh.cell_value(r, c)
                if t == 6 or (t == 1 and v == "") or (r, c) in hidden:
                    kind, text = "e", ""
                else:
                    kind = {1: "s", 2: "n", 3: "d", 4: "b", 5: "s"}[t]
                    text = cstr(v, t, bk.datemode) if t != 5 else xlrd.error_text_from_code.get(v, "#N/A")
                cells.append([r + 1, c + 1, kind, text, bold, color])
        used = [min(rows), min(cols), max(rows), max(cols)] if rows else [1, 1, 1, 1]
        sheets.append(dict(name=sh.name, visible=sh.visibility == 0, used=used,
                           merges=[[a + 1, c + 1, b, d] for (a, b, c, d) in sh.merged_cells],
                           cells=cells, shapes=[]))
    return dict(source=path.name, sheets=sheets)


def font_of(c):
    col = c.font.color.rgb if (c.font.color is not None and isinstance(c.font.color.rgb, str)) else None
    return dict(name=c.font.name, bold=bool(c.font.b), color=col[-6:] if col else None)


def xlsx_template(path):
    ws = openpyxl.load_workbook(path)["作業標準"]
    cells = []
    for row in ws.iter_rows(min_row=1, max_row=ws.max_row, max_col=17):
        for c in row:
            f = font_of(c)
            if c.value is None and not f["color"] and not f["bold"] and c.number_format != "@": continue
            cells.append(dict(r=c.row, c=c.column, v=c.value, fmt=c.number_format, **{"font": f}))
    return dict(name=ws.title, max_row=ws.max_row,
                merges=[[m.min_row, m.min_col, m.max_row, m.max_col] for m in ws.merged_cells.ranges],
                print_area=ws.print_area, row_breaks=[b.id for b in ws.row_breaks.brk], cells=cells)


def xlsx_expected(path):
    wb = openpyxl.load_workbook(path)
    ws = wb["転記結果"]; lg = wb["転記ログ"]
    values, fonts = {}, {}
    for row in ws.iter_rows():
        for c in row:
            if c.value is not None: values[c.coordinate] = c.value
            if c.font.name == "Meiryo UI": fonts[c.coordinate] = font_of(c)
    log = [list(r[:5]) for r in lg.iter_rows(min_row=2, values_only=True)]
    return dict(max_row=ws.max_row, values=values, fonts=fonts,
                merges=sorted([m.min_row, m.min_col, m.max_row, m.max_col] for m in ws.merged_cells.ranges),
                print_area=ws.print_area, row_breaks=[b.id for b in ws.row_breaks.brk], log=log)


def dump(obj, path):
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(obj, ensure_ascii=False, indent=0, default=str), encoding="utf-8")


if __name__ == "__main__":
    dump(xlsx_template(FX / "template" / "原紙_作業標準.xlsx"), OUT / "template.json")
    for code in CODES:
        dump(xls_grid(FX / "old" / f"{code}.xls"), OUT / "grids" / f"{code}.json")
        dump(xlsx_expected(FX / "vba_output" / f"{code}.xlsx"), OUT / "expected" / f"{code}.json")
    sys.path.insert(0, str(HERE))
    import vba_sim
    for code in EXTRA:
        dump(xls_grid(FX / "old" / f"{code}.xls"), OUT / "grids" / f"{code}.json")
        sim = vba_sim.run_book(str(FX / "old" / f"{code}.xls"))
        log = [[None if x in ("", 0) else (f"{x}行目" if i == 4 and isinstance(x, int) else x)
                for i, x in enumerate(r[:5])] for r in sim["log"]]
        dump(dict(source="vba_sim(VBA の手順を写した試算。VBA 実出力ではない)", new_pages=sim["newPages"],
                  writes={k: v[0] for k, v in sim["cells"].items()}, log=log), OUT / "predicted" / f"{code}.json")
    print("written", OUT)

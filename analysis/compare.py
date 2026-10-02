"""試算(vba_sim)の結果を VBA 実出力とセル単位で突き合わせる。

    python3 analysis/compare.py

比べるもの: 転記結果シートの値・書体(Meiryo UI・太字・色)・結合、転記ログ(処理日時を除く5列)。
解析専用。xlrd / openpyxl を使う(ラインPC向けのコードではない)。
"""
import sys, openpyxl, re
from pathlib import Path
HERE=Path(__file__).resolve().parent
sys.path.insert(0, str(HERE)); import vba_sim
FX=HERE/"fixtures"
PAIRS=[(f"old/{c}.xls",f"vba_output/{c}.xlsx",c) for c in ("7-3-1-1","7-1-2","11-3-1","14-5")]
U=str(FX)+"/"
tpl=openpyxl.load_workbook(FX/"template"/"原紙_作業標準.xlsx")["作業標準"]
def tplrow(r): return r if r<=29 else 30+(r-30)%23
def rgb(c):
    if c is None: return None
    try: return c.rgb if isinstance(c.rgb,str) else None
    except Exception: return None
summary=[]
for xls,xlsx,code in PAIRS:
    r=vba_sim.run_book(U+xls)
    wb=openpyxl.load_workbook(U+xlsx); ws=wb["転記結果"]; lg=wb["転記ログ"]
    actual={}
    for row in ws.iter_rows():
        for c in row:
            if c.value is None: continue
            t=tpl.cell(tplrow(c.row),c.column).value
            if c.row in range(1,11) or c.row in (28,29) or (c.row>=30 and tplrow(c.row) in (30,31,32,52)):
                if t==c.value: continue
            actual[c.coordinate]=c
    pred=r["cells"]
    vdiff=[];fdiff=[]
    for k in sorted(set(actual)|set(pred), key=lambda a:(int(re.sub(r'\D','',a)),a)):
        av=actual[k].value if k in actual else None
        pv=pred[k][0] if k in pred else None
        if av!=pv: vdiff.append((k,pv,av)); continue
        if k in pred and pred[k][2] and pred[k][2].get("name")=="Meiryo UI":
            c=actual[k]; pf=pred[k][2]
            tc=tpl.cell(tplrow(c.row),c.column).font
            prgb="FF%02X%02X%02X"%tuple(pf["color"]) if pf["color"] else rgb(tc.color)
            pb=pf["bold"] if pf["bold"] is not None else bool(tc.b)
            if c.font.name!="Meiryo UI" or bool(c.font.b)!=pb or rgb(c.font.color)!=prgb:
                fdiff.append((k,f"pred b={pf['bold']} {prgb}",f"act {c.font.name} b={c.font.b} {rgb(c.font.color)}"))
    # merges
    am=set(map(str,ws.merged_cells.ranges))
    pm=set(str(m) for m in tpl.merged_cells.ranges if int(re.sub(r'\D','',str(m).split(':')[0]))<=29)
    for p in range(2,r["newPages"]+1):
        top=29+(p-2)*23+1
        for m in tpl.merged_cells.ranges:
            if 30<=m.min_row<=52:
                pm.add(f"{openpyxl.utils.get_column_letter(m.min_col)}{m.min_row-30+top}:{openpyxl.utils.get_column_letter(m.max_col)}{m.max_row-30+top}")
    for op,rg in r["merge_ops"]:
        if op=="unmerge": pm.discard(rg)
        else: pm.add(rg)
    mdiff=(sorted(pm-am),sorted(am-pm))
    # log
    alog=[tuple(x if x is not None else None for x in row[:5]) for row in lg.iter_rows(min_row=2,values_only=True)]
    plog=[tuple(row) for row in r["log"]]
    ldiff=[(i,p_,a_) for i,(p_,a_) in enumerate(zip(plog,alog)) if p_!=a_]
    summary.append((code,len(actual),len(pred),vdiff,fdiff,mdiff,len(alog),len(plog),ldiff,ws.max_row,r["newPages"]))
for code,na,np_,vd,fd,md,nla,nlp,ld,mr,npg in summary:
    print(f"===== {code}: 実出力セル {na} / 予測セル {np_} / 値の不一致 {len(vd)} / 書体の不一致 {len(fd)} / 結合の不一致 {len(md[0])+len(md[1])} / ログ 実{nla}行 予{nlp}行 不一致{len(ld)} / 行数 実{mr} 予ページ{npg}")
    for x in vd[:12]: print("   VAL",x)
    for x in fd[:8]: print("   FONT",x)
    if md[0] or md[1]: print("   MERGE pred-only",md[0][:8],"act-only",md[1][:8])
    for x in ld[:6]: print("   LOG",x)

import xlrd,sys
from xlrd.formula import colname
def a1(r,c): return f"{colname(c)}{r+1}"
def dump(f,sheetnames=None,out=sys.stdout):
    bk=xlrd.open_workbook(f,formatting_info=True)
    for sh in bk.sheets():
        if sheetnames and sh.name not in sheetnames: continue
        print(f"=== [{sh.name}] rows={sh.nrows} cols={sh.ncols}",file=out)
        mtop={}
        for (rlo,rhi,clo,chi) in sh.merged_cells:
            mtop[(rlo,clo)]=f"{a1(rlo,clo)}:{a1(rhi-1,chi-1)}"
        print("merges:",sorted(mtop.values(),key=lambda s:(int(''.join(ch for ch in s.split(':')[0] if ch.isdigit())),s)),file=out)
        for r in range(sh.nrows):
            for c in range(sh.ncols):
                v=sh.cell_value(r,c); t=sh.cell_type(r,c)
                if t in (0,6) or (isinstance(v,str) and v==''): continue
                xf=bk.xf_list[sh.cell_xf_index(r,c)]; fnt=bk.font_list[xf.font_index]
                if t==3:
                    try: v="DATE:"+str(xlrd.xldate_as_datetime(v,bk.datemode).date())
                    except Exception: pass
                m=mtop.get((r,c),"")
                print(f"  {a1(r,c):6} t={t} {v!r} {('M='+m) if m else ''} b={fnt.bold} col={fnt.colour_index} fmt={bk.format_map[xf.format_key].format_str!r}",file=out)
if __name__=="__main__":
    dump(sys.argv[1], sys.argv[2:] or None)

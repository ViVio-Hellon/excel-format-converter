# -*- coding: utf-8 -*-
"""解析専用: modJisTransfer の文字列転記を VBA の手順どおりになぞる試算器(実装ではない)。
Excel 依存の挙動は前提を ASSUME に列挙し、結果は「予測」として扱う。"""
import re, sys, datetime, json
import xlrd
from xlrd.formula import colname

ASSUME = {
 "trim_fullwidth": True,   # VBA Trim が全角スペースも削る(日本語環境)
}
def col_letter(c): return colname(c-1)
def a1(r,c): return f"{col_letter(c)}{r}"

# ---------------- 文字列関数 ----------------
WS = {32,12288,160,8239,8288,65279,9} | set(range(8192,8203))
def normalize(s): return "".join(ch for ch in s if ord(ch) not in WS)
def vtrim(s):
    chars = " 　" if ASSUME["trim_fullwidth"] else " "
    return s.strip(chars)
Z2H = str.maketrans("０１２３４５６７８９","0123456789")
def is_numeric_str(s):
    t = vtrim(s).translate(Z2H).replace(",","")
    return bool(re.fullmatch(r"[+-]?(\d+\.?\d*|\.\d+)([eE][+-]?\d+)?", t))
def is_date_str(s):
    t = vtrim(s).translate(Z2H)
    for f in ("%Y/%m/%d","%Y-%m-%d","%Y/%m/%d %H:%M:%S","%m/%d","%Y年%m月%d日"):
        try: datetime.datetime.strptime(t,f); return True
        except ValueError: pass
    return False

class Sheet:
    def __init__(self, bk, sh):
        self.name, self.visible = sh.name, sh.visibility == 0
        self.val, self.bold, self.color = {}, {}, {}
        self.merge_of = {}
        rows=[];cols=[]
        for r in range(sh.nrows):
            for c in range(sh.ncols):
                t = sh.cell_type(r,c)
                if t != 0: rows.append(r+1); cols.append(c+1)
                if t == 0: continue
                xf0 = bk.xf_list[sh.cell_xf_index(r,c)]; f0 = bk.font_list[xf0.font_index]
                fonts=[f0]+[bk.font_list[fi] for (_,fi) in sh.rich_text_runlist_map.get((r,c),[])]
                self.bold[(r+1,c+1)] = bool(f0.bold) if len({x.bold for x in fonts})==1 else None
                self.color[(r+1,c+1)] = (bk.colour_map.get(f0.colour_index) or (0,0,0)) if len({x.colour_index for x in fonts})==1 else "MIXED"
                if t == 6: continue
                v = sh.cell_value(r,c)
                if t == 3: v = xlrd.xldate_as_datetime(v, bk.datemode)
                elif t == 4: v = bool(v)
                elif t == 1 and v == "": continue
                self.val[(r+1,c+1)] = v
        for (rlo,rhi,clo,chi) in sh.merged_cells:
            area=(rlo+1,clo+1,rhi,chi)
            for r in range(rlo+1,rhi+1):
                for c in range(clo+1,chi+1): self.merge_of[(r,c)] = area
            for r in range(rlo+1,rhi+1):
                for c in range(clo+1,chi+1):
                    if (r,c)!=(rlo+1,clo+1): self.val.pop((r,c),None)
        if rows: self.used=(min(rows),min(cols),max(rows),max(cols))
        else: self.used=(1,1,1,1)
    def v(self,r,c): return self.val.get((r,c))
    def empty(self,r,c): return (r,c) not in self.val
    def cstr(self,r,c):
        v=self.v(r,c)
        if v is None: return ""
        if isinstance(v,bool): return "True" if v else "False"
        if isinstance(v,float): return str(int(v)) if v==int(v) else repr(v)
        if isinstance(v,datetime.datetime):
            return v.strftime("%Y/%m/%d") if v.time()==datetime.time(0) else v.strftime("%Y/%m/%d %H:%M:%S")
        return str(v)
    def merged(self,r,c): return (r,c) in self.merge_of
    def area(self,r,c): return self.merge_of.get((r,c),(r,c,r,c))
    def topleft(self,r,c): a=self.area(r,c); return (a[0],a[1])

# ---------------- 定義(VBA と同じ) ----------------
HEADERS=[("分類No","分類ＮＯ|分類Ｎ０|分類NO|分類N0|分類","B7"),("区分","区分","D7"),("工程","工程","E7"),
 ("作業名","作業名","F7"),("危険度レベル","危険度レベル","G7"),("制定","制定","J6"),("改定","改定|改訂","J7")]
BLOCKS=[("作業手順","作業手順","C"),("急所","急所|成否","F"),("使用治工具","使用治工具","G"),
 ("判定基準","判定基準","H"),("異常処置","異常処置","J"),("備考","備考","K")]
EXTRA="課長|組長|作業長|危険度レベル|品証|制定|改定|改訂|区分|工程|作業名|分類|ＮＯ|NO"
EXCLUDE="改訂履歴|RA|危険源分析例|目次|表紙".split("|")
TPL_P1_ROWS,TPL_P2_ROWS=29,23
D1S,D1E,D2S,D2E=11,27,4,22
MAX_TRAIL=10

def find_kw(sh, r1,c1,r2,c2, keys):
    keys=[normalize(k) for k in keys.split("|")]
    best_s=best_j=None
    for r in range(r1,r2+1):
        for c in range(c1,c2+1):
            if sh.empty(r,c): continue
            n=normalize(sh.cstr(r,c))
            if any(k and k in n for k in keys):
                if best_s is None or c<best_s[1]: best_s=(r,c)
            else:
                j=n
                for k2 in range(1,6):
                    if sh.empty(r,c+k2): break
                    j+=normalize(sh.cstr(r,c+k2))
                if any(k and k in j for k in keys):
                    if best_j is None or c<best_j[1]: best_j=(r,c)
    return (best_s,"単セル") if best_s else ((best_j,"右連結") if best_j else (None,None))

def label_like(s):
    n=normalize(s)
    if not n: return False
    allk="|".join(h[1] for h in HEADERS)+"|"+"|".join(b[1] for b in BLOCKS)+"|"+EXTRA
    return any(len(normalize(k))>=2 and n.startswith(normalize(k)) for k in allk.split("|"))
def blank_date(s):
    n=normalize(s)
    if not n or "年" not in n or "日" not in n: return False
    return not any(ch.isdigit() for ch in n.translate(Z2H))

def adjacent(sh, hit, keys):
    r,c=hit; a=sh.area(r,c)
    def cell(rr,cc):
        tl=sh.topleft(rr,cc); return vtrim(sh.cstr(*tl)), tl
    s,pos=cell(a[0],a[3]+1)
    if s and not label_like(s) and not blank_date(s): return s,"右隣",pos
    s,pos=cell(a[2]+1,a[1])
    if s and not label_like(s) and not blank_date(s): return s,"真下",pos
    self_=vtrim(sh.cstr(r,c))
    for k in keys.split("|"):
        p=self_.find(k)
        if p>=0:
            w=self_[p+len(k):]
            while w and w[0] in ":： 　": w=w[1:]
            w=vtrim(w)
            if w and not blank_date(w): return w,"同一セル",(r,c)
            break
    s,pos=cell(a[2]+1,a[3]+1)
    if not label_like(s) and not blank_date(s): return s,"右下",pos
    return "", "なし", None

def seireki(s):
    if "年" not in s and is_date_str(s):
        t=vtrim(s).translate(Z2H)
        for f in ("%Y/%m/%d","%Y-%m-%d","%Y/%m/%d %H:%M:%S"):
            try: d=datetime.datetime.strptime(t,f); return f"{d.year}年{d.month}月{d.day}日","IsDate"
            except ValueError: pass
        return s,"IsDate(要ロケール確認)"
    n=normalize(s).translate(Z2H)
    if not n: return s,"空"
    py,pm,pd=n.find("年"),n.find("月"),n.find("日")
    if py<0 or pm<0 or pm<py: return s,"原文"
    head=n[:py]; note=""
    if head[:2]=="平成": base,y=1988,head[2:]
    elif head[:2]=="令和": base,y=2018,head[2:]
    elif head[:2]=="昭和": base,y=1925,head[2:]
    elif head[:1].upper()=="H": base,y=1988,head[1:]
    elif head[:1].upper()=="R": base,y=2018,head[1:]
    elif head[:1].upper()=="S": base,y=1925,head[1:]
    elif is_numeric_str(head):
        if len(head)==4: base,y=0,head
        else: base,y,note=1988,head,"年号なし→平成推定"
    else: return s,"原文"
    if not is_numeric_str(y): return s,"原文"
    yy=int(float(y))+base
    mon=n[py+1:pm]
    if not is_numeric_str(mon): return s,"原文"
    mm=int(float(mon))
    if pd>pm:
        dd_s=n[pm+1:pd]
        if not is_numeric_str(dd_s): return s,"原文"
        dd=int(float(dd_s))
    else: dd=1; note+=" 日なし→1日"
    if yy<1900 or yy>2100 or not 1<=mm<=12 or not 1<=dd<=31: return s,"範囲外→原文"
    return f"{yy}年{mm}月{dd}日", (note.strip() or "和暦")

def last_row(sh):
    m=0
    for c in range(1,27):
        rs=[r for (r,cc) in sh.val if cc==c]
        r=max(rs) if rs else 1
        m=max(m,r)
    return m if m>=1 else 100

def block_ranges(sh):
    rs=[]
    for name,keys,col in BLOCKS:
        hit,how=find_kw(sh,1,1,100,26,keys)
        rs.append(dict(name=name,found=hit is not None,colFrom=hit[1] if hit else 0,colTo=0,hit=hit,how=how))
    n=len(rs)
    for i in range(n-1):
        for j in range(i+1,n):
            if rs[j]["found"] and rs[i]["found"]:
                if rs[j]["colFrom"]<rs[i]["colFrom"]: rs[i],rs[j]=rs[j],rs[i]
            elif rs[j]["found"] and not rs[i]["found"]: rs[i],rs[j]=rs[j],rs[i]
    used_last_col=sh.used[3]
    for i in range(n):
        if rs[i]["found"]:
            if i<n-1 and rs[i+1]["found"]:
                rs[i]["colTo"]=rs[i+1]["colFrom"]-1 if rs[i+1]["colFrom"]>rs[i]["colFrom"] else rs[i]["colFrom"]
            else: rs[i]["colTo"]=used_last_col
    shifts=[]
    lr=sh.used[2]
    for i in range(n):
        x=rs[i]
        if x["found"] and x["colFrom"]>1:
            ch,cp=x["colFrom"],x["colFrom"]-1
            cntH=sum(1 for r in range(1,lr+1) if not sh.empty(r,ch) and vtrim(sh.cstr(r,ch))!="")
            cntP=sum(1 for r in range(1,lr+1) if not sh.empty(r,cp) and vtrim(sh.cstr(r,cp))!="")
            if cntP>0 and cntP>=cntH*2:
                conf=next((j for j in range(n) if j!=i and rs[j]["found"] and rs[j]["colTo"]==cp),-1)
                if conf>=0:
                    rs[conf]["colTo"]-=1; x["colFrom"]=cp
                    shifts.append(f"{x['name']}: 見出し列{col_letter(ch)}({cntH}件)より手前{col_letter(cp)}({cntP}件)が濃い→{rs[conf]['name']}から1列譲受")
                elif i==0 or not any(j!=i and rs[j]["found"] and rs[j]["colFrom"]<=cp<=rs[j]["colTo"] for j in range(n)):
                    x["colFrom"]=cp
                    shifts.append(f"{x['name']}: 見出し列{col_letter(ch)}({cntH}件)より手前{col_letter(cp)}({cntP}件)が濃い→範囲拡張")
    return rs,shifts

def join(sh,r1,c1,r2,c2,strict=False):
    r1,r2=min(r1,r2),max(r1,r2); c1,c2=min(c1,c2),max(c1,c2)
    out=[];seen=set()
    for r in range(r1,r2+1):
        for c in range(c1,c2+1):
            if sh.merged(r,c):
                a=sh.area(r,c)
                ok=(r1<=a[0]<=r2 and c1<=a[1]<=c2) if not strict else (a[0]>=r1 and a[2]<=r2 and a[1]>=c1 and a[3]<=c2)
                if ok and (a[0],a[1]) not in seen:
                    seen.add((a[0],a[1]))
                    s=vtrim(sh.cstr(a[0],a[1]))
                    if s: out.append(s)
            else:
                if not sh.empty(r,c):
                    s=vtrim(sh.cstr(r,c))
                    if s: out.append(s)
    return "\n".join(out)

def is_num_val(v):
    if v is None: return True, 0
    if isinstance(v,bool): return True, (-1 if v else 0)
    if isinstance(v,float): return True, v
    if isinstance(v,datetime.datetime): return False, None
    if is_numeric_str(v): return True, float(vtrim(v).translate(Z2H).replace(",",""))
    return False, None

AB_EXCL="|ＮＯ|NO|作業手順|急所|成否|使用治工具|判定基準|異常処置|備考|分類No|分類|区分|工程|作業名|危険度レベル|制定|改定|改訂|課長|組長|作業長|品証|"
def detect_ab(sh,cf,ct,first):
    hit,_=find_kw(sh,1,cf,first-1,ct,"作業手順")
    if not hit: return None
    r=hit[0]+1
    if r>=first: return None
    cands=[]
    for c in range(cf,ct+1):
        s=vtrim(sh.cstr(r,c)) if not sh.empty(r,c) else ""
        if 3<=len(s)<=20 and not is_numeric_str(s) and not is_date_str(s) and ("|"+normalize(s)+"|") not in AB_EXCL:
            cands.append((c,s))
    if len(cands)>=2 and cands[1][0]>cands[0][0]: return dict(colA=cands[0][0],nameA=cands[0][1],colB=cands[1][0],nameB=cands[1][1],row=r)
    return None

# ---------------- 出力側(新書式) ----------------
def rng_addr(r1,c1,r2,c2):
    r1,r2=min(r1,r2),max(r1,r2); c1,c2=min(c1,c2),max(c1,c2)
    return a1(r1,c1) if (r1,c1)==(r2,c2) else f"{a1(r1,c1)}:{a1(r2,c2)}"
def coerce(v):
    """Range.Value に文字列を入れたときの Excel の変換(実出力で確認: 数字だけの文字列は数値になる)"""
    if isinstance(v,str):
        t=v.strip()
        if re.fullmatch(r"[+-]?\d+(\.\d+)?",t): return int(t) if re.fullmatch(r"[+-]?\d+",t) else float(t)
    if isinstance(v,float) and v==int(v): return int(v)
    return v
class LogSheet:
    """WriteLog の再現: 次の行は A 列の最終行+1。P=0 の行は A 列が空なので次の行に上書きされる"""
    def __init__(s): s.rows=[["旧書式ページ","項目名","結果","旧書式の検出位置","新書式の配置行"]]
    def write(s,P,name,result,pos,placed):
        last=max(i for i,row in enumerate(s.rows) if row[0] not in (None,""))
        r=last+1
        while len(s.rows)<=r: s.rows.append([None]*5)
        row=s.rows[r]
        if P>0: row[0]=f"{P}枚目"
        row[1]=name; row[2]=result; row[3]=pos if pos!="" else None
        if placed>0: row[4]=f"{placed}行目"
class Out:
    def __init__(s,pitch):
        s.pitch=pitch; s.page=1; s.cur=D1S; s.end=D1E; s.cells={}; s.ops=[]; s.lg=LogSheet(); s.merge_ops=[]
    @property
    def log(s): return s.lg.rows[1:]
    def page_top(s,p): return 1 if p<=1 else TPL_P1_ROWS+(p-2)*TPL_P2_ROWS+1
    def add_page(s,why):
        top=s.page_top(s.page+1); s.page+=1; s.cur=top+D2S-1; s.end=top+D2E-1
        s.ops.append(f"ページ{s.page}追加(先頭{top}行 明細{s.cur}〜{s.end}){why}")
        s.lg.write(0,"(システム)",f"{s.page}枚目を自動追加","",s.cur)
    def ensure(s):
        if s.cur<=s.end: return
        s.add_page("")
    def write(s,addr,val,src,font):
        s.cells[addr]=(coerce(val),src,font)

def src_font(ws,r,c):
    tl=ws.topleft(r,c)
    col=ws.color.get(tl,(0,0,0)); b=ws.bold.get(tl,False)
    # セル内で色/太字が混在すると Font.Color/Bold は Null → VBA は変更しない(None=原紙のまま)
    return dict(name="Meiryo UI",bold=b,color=None if col=="MIXED" else col)
def run_book(path, pitch=2, do_text=True):
    bk=xlrd.open_workbook(path,formatting_info=True)
    sheets=[Sheet(bk,sh) for sh in bk.sheets()]
    pages=[];cnt=0
    for ws in sheets:
        if not ws.visible: continue
        if any(e and (ws.name==e or ws.name.startswith(e)) for e in EXCLUDE): continue
        cnt+=1
        hit,_=find_kw(ws,*ws.used,"ページ中") if ws.val else (None,None)
        pno=cnt; how="ブック順(表記なし)"
        if hit:
            sv=normalize(ws.cstr(*hit)); p=sv.find("ページ中")
            if p>=0:
                num=""
                for ch in sv[p+4:]:
                    if ch.isdigit(): num+=ch.translate(Z2H)
                    elif num: break
                if num: pno=int(num); how=f"「{ws.cstr(*hit)}」"
                else: how=f"「{ws.cstr(*hit)}」に番号なし→ブック順"
            else: how=f"「{ws.cstr(*hit)}」は連結一致のみ→ブック順"
        pages.append([ws,pno,how])
    for i in range(len(pages)-1):
        for j in range(i+1,len(pages)):
            if pages[j][1]<pages[i][1]: pages[i],pages[j]=pages[j],pages[i]
    o=Out(pitch); report=dict(file=path,pages=[],headers=[],details=[],notes=[])
    for p,(ws,pno,how) in enumerate(pages,1):
        report["pages"].append(dict(order=p,sheet=ws.name,pno=pno,how=how))
    for oldP,(ws,_,_) in enumerate(pages,1):
        if oldP==1:
            for name,keys,dest in HEADERS:
                hit,how=find_kw(ws,1,1,100,26,keys)
                if not hit:
                    report["headers"].append(dict(item=name,dest=dest,hit=None,result="未検出のためスキップ",value="")); o.lg.write(*((oldP,name,"未検出のためスキップ","",0))); continue
                val,where,pos=adjacent(ws,hit,keys)
                if val=="":
                    report["headers"].append(dict(item=name,dest=dest,hit=a1(*hit),result="キーワードは有るがデータ空欄",value="")); o.lg.write(*((oldP,name,"キーワードは有るがデータ空欄",f"{ws.name}!{a1(*hit)}",0))); continue
                raw=val; conv=""
                if name in ("制定","改定"):
                    val,conv=seireki(val)
                font=src_font(ws,*hit)
                o.write(dest,val,f"{ws.name}!{a1(*hit)}",font)
                report["headers"].append(dict(item=name,dest=dest,hit=f"{a1(*hit)}({how})",where=f"{where} {a1(*pos) if pos else ''}",raw=raw,value=val,conv=conv,font=font,result="転記成功"))
                o.lg.write(*((oldP,name,"転記成功",f"{ws.name}!{a1(*hit)}",7 if dest[1]=="7" else 6)))
        rs,shifts=block_ranges(ws)
        info=dict(sheet=ws.name,oldP=oldP,blocks=[(x["name"],x["found"],a1(*x["hit"]) if x["hit"] else None,x["how"],col_letter(x["colFrom"]) if x["found"] else "",col_letter(x["colTo"]) if x["found"] else "") for x in rs],shifts=shifts,used=ws.used,items=[])
        lr=last_row(ws); info["lastRow"]=lr
        nos=[]
        for r in range(1,lr+1):
            for c in (1,2):
                ok,num=is_num_val(ws.v(r,c))
                if ok and num is not None and num>0 and num==int(num): nos.append(r)
        info["noRows"]=[(r,ws.cstr(r,1) or ws.cstr(r,2)) for r in nos]
        if not nos:
            o.lg.write(*((oldP,"(明細)","NO列が検出できず明細スキャンをスキップ",ws.name,0)))
            report["details"].append(info); continue
        ab=None
        wsr=next((x for x in rs if x["name"]=="作業手順" and x["found"]),None)
        if wsr: ab=detect_ab(ws,wsr["colFrom"],wsr["colTo"],nos[0])
        info["ab"]=ab
        for i,rf in enumerate(nos):
            rt=nos[i+1]-1 if i<len(nos)-1 else min(rf+MAX_TRAIL-1,lr)
            if rt<rf: rt=rf
            o.ensure(); dr=o.cur; wrote=False; item=dict(no=ws.cstr(rf,1),rows=f"{rf}-{rt}",destRow=dr,vals={})
            for x in rs:
                if not x["found"]: continue
                if x["name"]=="作業手順" and ab:
                    kyu=next((y for y in rs if y["name"]=="急所" and y["found"]),None)
                    end=x["colTo"]
                    if kyu and kyu["colFrom"]-1<x["colTo"]: end=kyu["colFrom"]-1
                    va=join(ws,rf,ab["colA"],rt,ab["colB"]-1); vb=join(ws,rf,ab["colB"],rt,end,strict=True)
                    wrote=True
                    if va or vb:
                        o.merge_ops.append(("unmerge",f"C{dr}:E{dr}"))
                        if va: o.merge_ops.append(("merge",f"C{dr}:D{dr}")); o.write(f"C{dr}",va,"AB-A",src_font(ws,rf,ab["colA"])); item["vals"]["作業手順A(C:D)"]=va
                        if vb: o.write(f"E{dr}",vb,"AB-B",src_font(ws,rf,ab["colB"])); item["vals"]["作業手順B(E)"]=vb
                        o.lg.write(*((oldP,"作業手順(AB分担)","転記成功",f"{ws.name}!{rf}行",dr)))
                    continue
                s=join(ws,rf,x["colFrom"],rt,x["colTo"])
                if s:
                    col=dict((b[0],b[2]) for b in BLOCKS)[x["name"]]
                    r1,c1=min(rf,rt),min(x["colFrom"],x["colTo"])
                    o.write(f"{col}{dr}",s,x["name"],src_font(ws,r1,c1)); item["vals"][x["name"]]=s; wrote=True
                    o.lg.write(*((oldP,x["name"],"転記成功",f"{ws.name}!{rng_addr(rf,x['colFrom'],rt,x['colTo'])}",dr)))
                elif x["name"]!="作業手順":
                    o.lg.write(*((oldP,x["name"],"データ空欄のためスキップ",f"{ws.name}!{rng_addr(rf,x['colFrom'],rt,x['colTo'])}",0)))
            if wrote:
                o.write(f"B{dr}",ws.v(rf,1),"NO",dict(name="ＭＳ Ｐゴシック",bold=None,color=None)); o.cur=dr+o.pitch
            else: item["destRow"]=None
            item["wrote"]=wrote
            info["items"].append(item)
        report["details"].append(info)
    report["newPages"]=o.page; report["ops"]=o.ops; report["log"]=o.log; report["cells"]=o.cells; report["merge_ops"]=o.merge_ops
    return report

if __name__=="__main__":
    r=run_book(sys.argv[1], int(sys.argv[2]) if len(sys.argv)>2 else 2)
    print("FILE",r["file"]); print("PAGES",r["pages"])
    for h in r["headers"]: print("HDR",h)
    for d in r["details"]:
        print("--- sheet",d["sheet"],"oldP",d["oldP"],"used",d["used"],"lastRow",d["lastRow"])
        for b in d["blocks"]: print("   BLK",b)
        for s in d["shifts"]: print("   SHIFT",s)
        print("   NO rows",d["noRows"]); print("   AB",d.get("ab"))
        for it in d["items"]:
            print(f"   NO{it['no']} rows {it['rows']} -> {it['destRow']}")
            for k,v in it["vals"].items(): print(f"        {k}: {v!r}")
    print("NEWPAGES",r["newPages"],r["ops"])

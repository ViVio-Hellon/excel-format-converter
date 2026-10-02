import olefile,struct,sys,xlrd
OT={0:'Group',1:'Line',2:'Rectangle',3:'Oval',4:'Arc',5:'Chart',6:'Text',7:'Button',8:'Picture',9:'Polygon',11:'CheckBox',12:'OptionBtn',14:'Label',18:'ListBox',20:'ComboBox',25:'Comment',30:'OfficeArt'}
def cl(n):
    s='';n+=1
    while n: n,r=divmod(n-1,26); s=chr(65+r)+s
    return s
def run(path):
    data=olefile.OleFileIO(path).openstream('Workbook').read()
    bk=xlrd.open_workbook(path,on_demand=True); names=bk.sheet_names()
    pos=0; sheet=-1; out={}
    while pos+4<=len(data):
        rt,ln=struct.unpack_from('<HH',data,pos); body=data[pos+4:pos+4+ln]; pos+=4+ln
        if rt==0x0809:
            dt=struct.unpack_from('<H',body,2)[0]
            if dt==0x10: sheet+=1; out[sheet]={'obj':{},'anch':[],'pics':0}
        if sheet<0: continue
        if rt==0x005D and len(body)>=6:
            ft,cb,ot=struct.unpack_from('<HHH',body,0)
            if ft==0x15: k=OT.get(ot,str(ot)); out[sheet]['obj'][k]=out[sheet]['obj'].get(k,0)+1
        if rt in (0x00EC,0x003C):
            i=0
            while i+8<=len(body):
                verinst,typ,l=struct.unpack_from('<HHI',body,i)
                if typ==0xF010 and l>=18:
                    f,c1,dx1,r1,dy1,c2,dx2,r2,dy2=struct.unpack_from('<9H',body,i+8)
                    out[sheet]['anch'].append(f"{cl(c1)}{r1+1}-{cl(c2)}{r2+1}")
                if (verinst&0xF)==0xF: i+=8
                else: i+=8+l
    print("#####",path)
    for s,v in out.items():
        print(f"  [{names[s]}] OBJ={v['obj']} anchors={len(v['anch'])}")
        if v['anch']: print("      ",", ".join(v['anch'][:40]))
for p in sys.argv[1:]: run(p)

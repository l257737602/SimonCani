"""Collect original simple-font codes *before* ToUnicode. Local, reproducible index."""
import hashlib, io, json, sqlite3, sys
from collections import Counter
from pathlib import Path
from pdfminer.pdfpage import PDFPage
from pdfminer.pdfinterp import PDFResourceManager, PDFPageInterpreter
from pdfminer.pdfdevice import PDFTextDevice
from pdfminer.pdffont import PDFUnicodeNotDefined
import pypdf
from fontTools.cffLib import CFFFontSet, cffISOAdobeStrings
from fontTools.pens.recordingPen import RecordingPen

ROOT = Path(__file__).resolve().parent.parent
OUT = ROOT/'npt'
WORK = OUT/'work'
PDFS = sorted(ROOT.glob('Natural*/*.pdf'),key=lambda p:p.name)
def sha(b): return hashlib.sha256(b).hexdigest()
def write(p, d):
    p.write_text(json.dumps(d,ensure_ascii=False,indent=2)+'\n',encoding='utf-8')
def read(p):
    return json.loads(p.read_text(encoding='utf8'))
def geom(glyph):
    p=RecordingPen()
    glyph.draw(p)
    return [(op[0],tuple(i for pt in pts for i in pt)) for op,pts in p.value
            if op in ('moveTo','curveTo','lineTo')]
def simple_font(f):
    assert f['/Subtype']=='/Type1' and '/Differences' in f['/Encoding']
    encoding={}
    for part in f['/Encoding']['/Differences']:
        if isinstance(part,int): n=int(part)
        else:
            encoding[n]=str(part)[1:]
            n+=1
    top=CFFFontSet()
    top.decompile(io.BytesIO(f['/FontDescriptor']['/FontFile3'].get_data()),None)
    scale=top[0].FontMatrix[0]
    if 'charset' not in top[0].rawDict:
        top[0].charset=cffISOAdobeStrings[:top[0].numGlyphs]
    assert top[0].FontMatrix==[scale,0,0,scale,0,0]
    return encoding,top[0].CharStrings,scale*1000
class Resources(PDFResourceManager):
    def get_font(self,objid,spec):
        font=super().get_font(objid,spec)
        font.ref=objid
        return font
class Device(PDFTextDevice):
    def render_char(self,matrix,font,fontsize,scaling,rise,cid,ncs,graphicstate):
        wid=font.char_width(cid)*fontsize*scaling
        try: txt=font.to_unichr(cid)
        except PDFUnicodeNotDefined: txt=''
        a,b,c,d,x,y=matrix
        self.items.append((font.ref,cid,txt,round(x+rise*c,3),round(y+rise*d,3),
                           round(fontsize*(a*a+b*b)**0.5,3),int(abs(b)>0.001)))
        return wid

def scan():
    WORK.mkdir(exist_ok=True)
    db=sqlite3.connect(WORK/'pages.sqlite')
    db.executescript('''
    drop table if exists occurrences;
    drop table if exists pages;
    create table occurrences(doc int,page int,seq int,uid int,x real,y real,em real,rotated int);
    create table pages(doc int,page int,w real,h real,rotation int);
    ''')
    rows=[]; shapes=[]; ids={}; docs=[]; uidmap={}
    for did,path in enumerate(PDFS):
        pdf=pypdf.PdfReader(path)
        docs.append(dict(id=did,file=path.name,pages=len(pdf.pages),sha256=sha(path.read_bytes())))
        fonts={}
        for pg in pdf.pages:
            for ref in pg['/Resources']['/Font'].values():
                if ref.idnum in fonts: continue
                f=ref.get_object(); name=str(f['/BaseFont'])[1:]
                fonts[ref.idnum]=(name,*simple_font(f))
        manager=Resources()
        device=Device(manager)
        parser=PDFPageInterpreter(manager,device)
        totals=0
        with path.open('rb') as fd:
            for pgno,page in enumerate(PDFPage.get_pages(fd),1):
                device.items=[]
                parser.process_page(page)
                width=page.mediabox[2]-page.mediabox[0]; height=page.mediabox[3]-page.mediabox[1]
                db.execute('insert into pages values (?,?,?,?,?)',(did,pgno,width,height,page.rotate))
                batch=[]
                for seq,(ref,cid,txt,x,y,em,rot) in enumerate(device.items):
                    key=(did,ref,cid)
                    if key not in uidmap:
                        name,enc,cs,scale=fonts[ref]
                        gname=enc.get(cid)
                        if gname is None or gname not in cs:
                            raise ValueError((path,pgno,ref,name,cid,txt,gname))
                        g=cs[gname]; ops=geom(g)
                        if scale!=1:
                            ops=[(op,tuple(round(v*scale,4) for v in args)) for op,args in ops]
                        width1000=round(g.width*scale)
                        signature=sha(json.dumps([width1000,ops],separators=(',',':')).encode())
                        if signature not in ids:
                            ids[signature]=len(shapes)
                            shapes.append(dict(sid=len(shapes),width=width1000,sha256=signature,ops=ops))
                        uidmap[key]=len(rows)
                        rows.append(dict(uid=len(rows),doc=did,obj=ref,font=name,code=cid,
                                         name=gname,raw=txt,sid=ids[signature],count=0,first=pgno))
                    uid=uidmap[key]
                    rows[uid]['count']+=1
                    batch.append((did,pgno,seq,uid,x,y,em,rot))
                totals+=len(batch)
                db.executemany('insert into occurrences values (?,?,?,?,?,?,?,?)',batch)
                if pgno%30==0:print(path.name,pgno,totals,flush=True)
        assert pgno==len(pdf.pages)
        docs[-1].update(subsets=len(fonts),occurrences=totals)
        print(docs[-1],flush=True)
    db.executescript('create index bypage on occurrences(doc,page,seq); create index byuid on occurrences(uid);')
    db.commit()
    db.close()
    write(WORK/'sources.json',rows)
    write(WORK/'books.json',docs)
    (WORK/'shapes.json').write_text(json.dumps(shapes,separators=(',',':')),encoding='utf8')
    print('font slots',len(rows),'shapes including width',len(shapes))
if __name__=='__main__':scan()

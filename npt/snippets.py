"""Render one context per used font slot with PDFium, independently of pdfminer."""
from collections import defaultdict
import sqlite3, io, base64
import pypdfium2 as pdfium
from PIL import Image
from plan import WORK, PDFS, read, check_books
from scan import write

def firsts():
    with sqlite3.connect(WORK/'pages.sqlite') as db:
        # Min(rowid) chooses the first paint in page order. Source UID is
        # unique across all four documents and all embedded subsets.
        return db.execute('''select doc,page,seq,uid,x,y,em,rotated from occurrences
          where rowid in (select min(rowid) from occurrences group by uid) order by uid''').fetchall()

def make():
    check_books()
    shapes=read(WORK/'shapes.json')
    src=read(WORK/'sources.json')
    todo=defaultdict(list)
    first=firsts()
    assert len(src)==len(first)
    for rec,r in zip(first,src):
        d,pg,seq,uid,x,y,em,rot=rec
        assert uid==r['uid'] and pg==r['first'] and d==r['doc']
        sh=shapes[r['sid']]
        xpts=[v[-2] for op,v in sh['ops']]
        if not rot:
            x+=em*(min(xpts)+max(xpts))/2000 if xpts else em*sh['width']/2000
            y+=em*0.23
        todo[d,pg].append((uid,x,y,em,rot))
    snippets=['']*len(src)
    scale=3
    for d,path in enumerate(PDFS):
        doc=pdfium.PdfDocument(path)
        for pg in range(1,len(doc)+1):
            tasks=todo.get((d,pg))
            if not tasks:continue
            page=doc[pg-1]
            height=page.get_height()
            bitmap=page.render(scale=scale,grayscale=True)
            im=bitmap.to_pil()
            for uid,x,y,em,rot in tasks:
                a=round(x*scale);b=round((height-y)*scale)
                half=max(36,round(em*scale*(1.55 if rot else 1.05)))
                wide=half*4
                box=(a-wide,b-half,a+wide,b+half)
                region=Image.new('L',(wide*2,half*2),255)
                x0,y0,x1,y1=max(0,a-wide),max(0,b-half),min(im.width,a+wide),min(im.height,b+half)
                if x0<x1 and y0<y1:
                    region.paste(im.crop((x0,y0,x1,y1)),(x0-box[0],y0-box[1]))
                if half>54:
                    region=region.resize((432,108),Image.Resampling.LANCZOS)
                buf=io.BytesIO()
                region.save(buf,'WEBP',lossless=True,method=1)
                snippets[uid]=base64.b64encode(buf.getvalue()).decode('ascii')
            im.close();bitmap.close();page.close()
        doc.close()
        print(path.name,sum(bool(c) for c in snippets),flush=True)
    assert all(snippets)
    write(WORK/'snippets.json',snippets)

if __name__=='__main__':make()

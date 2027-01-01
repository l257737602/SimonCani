"""Convert this edition's PDF operators into native SVG shapes and anchored text.
Reads the checked source positions in pages.sqlite and refuses unknown operators.
The only output here is an intermediate file and the verified figure index. See README.md.
"""
import argparse, hashlib, json, math
from pathlib import Path
from contextlib import closing
from collections import Counter,defaultdict
from html import escape
from lxml import etree as ET
from pypdf import PdfReader
from english_plates import (OUT, WORK, PDFS, VOL, WIDTH, dbopen, inventory, ledger,
                            pageinfo, pid, seqs)
NS='http://www.w3.org/2000/svg'
def num(v):
    return f'{float(v):.4f}'.rstrip('0').rstrip('.') if v else '0'
def nums(v):return ' '.join(num(i)for i in v)
def color(a):
    c=list(map(float,a))
    if len(c)==4:
        c=[1-min(1,x+c[-1])for x in c[:3]]
    if len(c)==1:c*=3
    assert len(c)==3
    return '#'+''.join(f'{round(255*i):02x}'for i in c)
def stroke(g):
    s=f' stroke="{g["stroke"]}" stroke-width="{num(g["w"] or .2)}"'
    if g['J']:s+=' stroke-linecap="'+('butt','round','square')[g['J']]+'"'
    if g['j']:s+=' stroke-linejoin="'+('miter','round','bevel')[g['j']]+'"'
    elif g['M']!=4:s+=f' stroke-miterlimit="{num(g["M"])}"'
    if g['dash']:
        s+=f' stroke-dasharray="{nums(g["dash"])}" stroke-dashoffset="{num(g["phase"])}"'
    return s
def paint(g,fill,edge):
    s=(f' fill="{g["fill"]}"' if g['fill']!='#000000' else '') if fill else ' fill="none"'
    return s+(stroke(g) if edge else '')
def source_rows(db,d,p):
    rows=list(db.execute('select seq,x,y,em,sid,cp,chart_text,obj from evidence where doc=? and page=? order by seq',(d,p)))
    return [(i,x,y,em,sid,chr(cp) if cp is not None else chart,0 if cp is not None else obj)
            for i,x,y,em,sid,cp,chart,obj in rows]
def membership(figs):
    ids={}
    for f in figs:
        for n in seqs(f['ranges']):
            assert n not in ids,(f['id'],n)
            ids[n]=f['id']
    return ids
def box(f):
    x,y,X,Y=f['box']
    return x,842-Y,X-x,Y-y
def root(body,view):
    return f'<svg xmlns="{NS}" viewBox="{nums(view)}" width="{num(view[2])}pt" height="{num(view[3])}pt" xml:space="preserve">{body}</svg>'
def visible(rect,view):
    l,t,r,b=rect
    x,y,w,h=view
    return r>=x-.8 and l<=x+w+.8 and b>=y-.8 and t<=y+h+.8
def render(pg,rows,figs):
    ids=membership(figs)
    items=[]
    defs=[]
    stack=[]
    g=dict(fill='#000000',stroke='#000000',w=1.,J=0,j=0,M=10,dash=[],phase=0,clip=(),Tr=0)
    m=(1.,0.,0.,1.)
    at=0
    pending=[]
    points=[]
    path=[]
    newclip=False
    start=last=None
    def add(mark,bounds,s):
        for cid in reversed(g['clip']):
            s=f'<g clip-path="url(#{cid})">'+s+'</g>'
        items.append((mark,bounds,s))
    def flush():
        if not pending:return
        f,first=pending[0],pending[0][0]
        end=pending[-1][0]
        _,x,y,em,_,_,ar=f
        a,b,c,d=m
        norm=math.hypot(a,b)
        assert abs(norm-em)<.002,(first,em,m)
        mark=ids.get(first,'')
        extra=f' data-f="{mark}"' if mark else ''
        if ar:extra+=' class="ar'+(' bd'if ar in [13,15]else '')+(' it'if ar in [12,15]else '')+'"'
        if abs(a-d)<.0001 and a>0 and b==c==0:
            xs=nums(p[1]for p in pending)
            yy=num(842-y)
        else:
            xs=nums(((p[1]-x)*a+(p[2]-y)*b)/norm for p in pending)
            yy='0'
            extra+=' transform="matrix('+nums([a/norm,-b/norm,-c/norm,d/norm,x,842-y])+')"'
        data=''.join(p[5] for p in pending)
        assert len(data)==end-first+1
        attrs=paint(g,g['Tr']!=1,g['Tr'] in (1,2))
        add(mark,None,f'<text data-s="{first}" x="{xs}" y="{yy}" font-size="{num(em)}"{extra}{attrs}>{escape(data,quote=False)}</text>')
        pending.clear()
    def move(x,y):
        pt=float(x),842-float(y)
        points.append(pt)
        return pt
    contents=pg.get_contents()
    for args,op in (contents.operations if contents is not None else []):
        if op in (b'Tj',b'TJ'):
            length=sum(len(t if isinstance(t,bytes) else t.original_bytes)for t in (args[0] if op==b'TJ' else args) if isinstance(t,(str,bytes)))
            for i in range(at,at+length):
                r=rows[i]
                assert r[0]==i
                if pending:
                    _,x,y,em,sid,_,ar=pending[-1]
                    a,b,c,d=m
                    u,v=r[1]-x,r[2]-y
                    delta=(u*a+v*b)/(em*em)-WIDTH[sid]
                    if (ids.get(i)!=ids.get(i-1) or abs(v*a-u*b)>.004*em or
                        r[6]!=ar or abs(r[3]-em)>.002 or not (-.20<=delta<.21)):
                        flush()
                pending.append(r)
            at+=length
            continue
        if op in (b'TD',b'T*',b'Tw',b'Tc',b'Tf',b'cs',b'CS',b'i',b'gs',b'BDC',b'EMC',b'BX',b'EX'):continue
        flush()
        if op==b'Tm':m=tuple(map(float,args[:4]))
        elif op==b'BT':m=(1.,0.,0.,1.)
        elif op==b'ET':pass
        elif op==b'q':stack.append(g.copy())
        elif op==b'Q':g=stack.pop()
        elif op in (b'g',b'scn'):g['fill']=color(args)
        elif op in (b'G',b'SCN'):g['stroke']=color(args)
        elif op in (b'Tr',b'J',b'j'):g[op.decode()]=int(args[0])
        elif op in (b'w',b'M'):g[op.decode()]=float(args[0])
        elif op==b'd':g['dash'],g['phase']=args
        elif op==b'm':
            start=last=move(*args)
            path.append('M'+nums(last))
        elif op==b'l':
            last=move(*args)
            path.append('L'+nums(last))
        elif op in (b'v',b'c',b'y'):
            handles=[move(*args[j:j+2])for j in range(0,len(args),2)]
            if op==b'v':handles.insert(0,last)
            if op==b'y':handles.append(handles[-1])
            last=handles[-1]
            path.append('C'+nums(el for pt in handles for el in pt))
        elif op==b're':
            x,y,w,h=map(float,args)
            start=last=move(x,y)
            move(x+w,y+h)
            path.append('M'+nums(start)+'h'+num(w)+'v'+num(-h)+'h'+num(-w)+'Z')
        elif op==b'h':path.append('Z');last=start
        elif op in (b'W',b'W*'):newclip='evenodd' if op==b'W*' else 'nonzero'
        elif op in (b'S',b's',b'B',b'b',b'f',b'n'):
            if op in (b's',b'b'):path.append('Z')
            shape=''.join(path)
            if op!=b'n' and points:
                xs,ys=zip(*points)
                bounds=min(xs)-g['w'],min(ys)-g['w'],max(xs)+g['w'],max(ys)+g['w']
                add('',bounds,f'<path d="{shape}"{paint(g,op in (b"B",b"b",b"f"),op!=b"f")}/>')
            if newclip:
                cid='c'+str(len(defs))
                defs.append(f'<clipPath id="{cid}"><path clip-rule="{newclip}" d="{shape}"/></clipPath>')
                g['clip']=g['clip']+(cid,)
                newclip=False
            path.clear()
            points.clear()
            start=last=None
        elif op==b'sh':
            sh=pg['/Resources']['/Shading'][args[0]]
            fun=sh['/Function']
            assert sh['/ShadingType']==2 and fun['/FunctionType']==2 and fun['/N']==1
            x,y,X,Y=map(float,sh['/Coords'])
            l,b,r,t=map(float,sh.get('/BBox',[0,0,595,842]))
            sid='s'+str(len(defs))
            defs.append(f'<linearGradient id="{sid}" gradientUnits="userSpaceOnUse" x1="{num(x)}" y1="{num(842-y)}" x2="{num(X)}" y2="{num(842-Y)}"><stop stop-color="{color(fun.get("/C0",[0]))}"/><stop offset="1" stop-color="{color(fun.get("/C1",[1]))}"/></linearGradient>')
            add('',(l,842-t,r,842-b),f'<rect x="{num(l)}" y="{num(842-t)}" width="{num(r-l)}" height="{num(t-b)}" fill="url(#{sid})"/>')
        else:raise ValueError(op)
    flush()
    assert at==len(rows) and not stack and not newclip
    prefix='<defs>'+''.join(defs)+'</defs>' if defs else ''
    page=prefix+''.join(el for mark,bounds,el in items)
    separate={}
    for fig in figs:
        region=box(fig)
        separate[fig['id']]=prefix+''.join(el for mark,bounds,el in items if
            (bounds is None and mark==fig['id'])or(bounds is not None and visible(bounds,region)))
    return page,separate


def check_text(body,rows,selected,ids):
    svg=ET.fromstring(root(body,[0,0,595,842]).encode())
    seen=[]
    counts=Counter()
    for node in svg.iter():
        tag=ET.QName(node).localname
        counts[tag]+=1
        assert tag not in ('image','use','foreignObject','script'),tag
        if tag!='text':continue
        i=int(node.get('data-s'))
        value=node.text
        assert value and len(value)==len(node.get('x').split()),(i,value)
        indices=range(i,i+len(value))
        assert value==''.join(rows[n][5] for n in indices),(i,value)
        assert all(ids.get(n,'')==node.get('data-f','')for n in indices)
        xx=list(map(float,node.get('x').split()))
        y=float(node.get('y'))
        if transform:=node.get('transform'):
            a,b,c,d,e,f=map(float,transform[7:-1].split())
        else:a,b,c,d,e,f=1,0,0,1,0,0
        for n,x in zip(indices,xx):
            assert abs((a*x+c*y+e)-rows[n][1])<.06 and abs(842-(b*x+d*y+f)-rows[n][2])<.06,(n,x,y,rows[n])
        seen.extend(indices)
    assert seen==sorted(selected),(len(seen),len(selected),sorted(set(selected)-set(seen))[:6])
    return counts
def checksum(file):return hashlib.sha256(file.read_bytes()).hexdigest()
def sources():
    sources=json.loads((WORK/'books.json').read_text('utf-8'))
    assert len(sources)==len(PDFS)==4
    for d,meta in enumerate(sources):assert checksum(PDFS[d])==meta['sha256']
    return sources
def build_pages(db,records):
    figs=defaultdict(list)
    pages=[]
    drawings={}
    for f in records:figs[f['source'],f['page']].append(f)
    for d,src in enumerate(sources()):
        book=PdfReader(PDFS[d])
        for p,pg in enumerate(book.pages,1):
            ii=pid(d,p)
            try:
                rows=source_rows(db,d,p)
                fs=figs[d,p]
                body,single=render(pg,rows,fs)
                ids=membership(fs)
                check_text(body,rows,range(len(rows)),ids)
                for f in fs:
                    check_text(single[f['id']],rows,list(seqs(f['ranges'])),ids)
                vi,q,printed=pageinfo(d,p)
                pages.append(dict(id=ii,d=d,p=p,q=q,printed=printed,vol=VOL[vi],body=body,n=len(rows)))
                drawings.update(single)
                if p%25==0 or p==len(book.pages):print('Checked',ii,len(drawings),'figures',flush=True)
            except Exception:
                print(ii,flush=True)
                raise
    assert len(pages)==361 and len(drawings)==303
    return pages,drawings

def main():
    parser=argparse.ArgumentParser()
    parser.add_argument('intermediate',type=Path,help='A new raw.json for use with en_pack.cjs')
    args=parser.parse_args()
    if args.intermediate.exists():parser.error('Choose an unused filename')
    OUT.mkdir(exist_ok=True)
    with closing(dbopen()) as db:
        records=inventory(db)
        pages,drawings=build_pages(db,records)
    with args.intermediate.open('x',encoding='utf-8')as stream:
        json.dump([pages,drawings],stream,ensure_ascii=False)
    ledger(records,True)
if __name__=='__main__':main()

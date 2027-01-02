"""E03 / editable Chinese plate drafts. Offline build from local E02a + B-line tables.
Use --check for read-only audit or --build to regenerate.
"""
import argparse, base64, csv, hashlib, json, re, zipfile
from io import BytesIO, StringIO
from pathlib import Path
from collections import defaultdict, Counter
from functools import lru_cache
from lxml import etree as ET
from fontTools.ttLib import TTFont
from zh_plate_labels import translations

HERE=Path(__file__).resolve().parent
W=HERE/'work'
SRC=W/'english'
OUT=W/'chinese'
NAME='NPT-Chinese-Figures'
ZIP=OUT/(NAME+'.zip')
HTML=OUT/(NAME+'.html')
CN=HERE/'fonts/ChillRoundM-1.805/ChillRoundM.otf'
IPA=W/'SimonCani-NPT-Main.otf'
NS='http://www.w3.org/2000/svg'
TAG='{'+NS+'}'
CH=[*range(2,15),22]
def read(f):return f.read_text('utf-8-sig')
def jsonread(f):return json.loads(read(f))
def serialize(d):return json.dumps(d,ensure_ascii=False,separators=(',',':')).replace('<',r'\u003c')
def tab(f):
    with f.open(encoding='utf-8-sig',newline='') as h:return list(csv.DictReader(h,delimiter='\t'))
def tsv(items):
    b=StringIO()
    wr=csv.DictWriter(b,list(items[0]),delimiter='\t',lineterminator='\n')
    wr.writeheader()
    wr.writerows(items)
    return b.getvalue().encode('utf-8-sig')
def num(n):return f'{n:.4f}'.rstrip('0').rstrip('.') if n else '0'
def svgxml(node):return ET.tostring(node,encoding='unicode')
def svg(data):return ET.fromstring(data.encode() if isinstance(data,str)else data)
def digest(b):return hashlib.sha256(b).hexdigest()
def cs(s):return any('\u3400'<=t<='\u9fff' for t in s)
figs=jsonread(SRC/'inventory.json')
books=jsonread(W/'books.json')
plan=json.loads(read(HERE.parent/'project-plan.html').split('<script type="application/json" id="data">')[1].split('</script>')[0])
tasks=[(t['id'],c)for t in plan['tasks']for c in t.get('cuts',[])]
allrows=[dict(r,ch=c)for c in CH for r in tab(W/f'NPT-ZH-{c}-aligned.tsv')]
aligned={r['首书签']:r for r in allrows}
byid={r['段落']:r for r in allrows}
notes={r['段落']:r for c in CH if (W/f'zh-{c}-figures.tsv').exists() for r in tab(W/f'zh-{c}-figures.tsv')}
greek={r['图版书签']:r['段落'] for r in tab(W/'qa/NPT-ZH-22-plates.tsv')}
cells={r['bookmark']:r for v in ('First','Main','22') for r in tab(W/f'NPT-{v}.tsv')}
codes={chr(int(r['display_code'][2:],16)):int(r['shape_id'])for r in tab(HERE/'glyphs.tsv') if r['display_code'].startswith('U+')and r['display_code']!='U+0020'}
def cuts(pid):
    cut=[(t,k[0]) for t,k in tasks if k[0][0]==pid[0] and int(k[0][1:])<=int(pid[1:])<=int(k[1][1:])]
    assert len(cut)==1,(pid,cut)
    return cut[0]
def point(x):return (x['ch'],int(x['首书签'].split('_')[1]),int(x['首书签'].split('_')[-1]))
def metadata(i,f):
    key=f['label'].split(' (')[0]
    alt=f['caption_ref']
    kind=f['kind']
    if kind=='ornament':
        q=f['book_page']
        row=min((r for r in allrows if r['首书签'].startswith('MAIN_') and r['首书签'].split('_')[1]==str(q)),
                key=lambda r:abs(point(r)[-1]-int(f['id'].split('_')[-1])),default=None)
        if row is None:row=aligned[alt]
        if q==168:row=byid['M2163']
        name=('音调学扉页' if q==168 else key)+'　花饰'
        title=name
        hint=''
    else:
        row=aligned[alt]
        if i==5:row=byid['F362']
        pid=row['段落']
        hint=notes.get(pid,{}).get('译注','')
        name=notes.get(pid,{}).get('图题',key)
        if f['volume']=='22':
            lang=re.split('[（，。]',row['中文译文'].split(' ',1)[1])[0]
            lang={'§22.60':'早期原始印欧语','§22.61':'晚期原始印欧语'}.get(key,lang)
            assert 1<len(lang)<19,(key,lang)
            name=key+'　'+lang
            if kind=='table':
                title=name+'　字母、转写与读音'
                hint='每组三列分别列出希腊字母、拉丁字母转写和读音。词尾形、零音与声调说明随表排出。'
            else:
                title=name
                context=byid[greek[f['id']]]['中文译文']
                excerpt=re.sub(r'^22\.\d+\s*','',context).split('。')[0]
                if len(excerpt)>134:excerpt=re.split('[，；]',excerpt)[0]+'…'
                elif excerpt and not excerpt.endswith(('！','？','…','。')):excerpt+='。'
                hint='正文节选　'+excerpt
        elif i==5:
            title='§2.12　元音“项链”'
        elif i in (46,47):
            title='§7.32　罗曼语研究中常用的非 IPA 符号与读音'
            hint='逐项比较斜体记号和方括号内的读音。保留原书的并列写法与星号。'
        elif i==57:
            title='§8.21　元音音素的语言实例'
            hint='例词按原语言拼写。左、右两栏分别列不圆唇和圆唇元音音素。'
        elif i==62:
            title='§8.30　canIPA 元音音素与 offIPA 记号的对应'
            hint='并列的写法以“或”分开。等号、三横线与不等号沿用原图，请结合正文判读。'
        elif i==117:
            title='§10.6.5.2　中间发声类型的喉近音'
            hint='请对照图 10.6.5.2 和本节的喉部简记符号。'
        elif i in (171,172):
            title='§11.22　通用符号　'+('元音、辅音和构音方式' if i==171 else '音段、韵律和转写')
            hint='每栏左边为原书符号，右边为释义。跨行释义合读，保留各项的原书位置。'
        else:
            assert pid in notes,(i,pid)
            title=row['中文译文']
        if i==10:hint+=' 例语 a photographer 意为“一位摄影师”。'
        if i==61:hint+=' 图内实际有 43 个位置。原文的计数留待随章核对。'
        if i==162:hint+=' 图中的外语拼写用于对照发音。意语指意大利语，NA 和 RM 保留原地域缩写。'
        if i==206:hint=hint.replace('下表','分章译稿的表格')
        if i==205:hint=hint.replace('下表列出图中各项的中文译名。','')
    pid=row['段落']
    if f['part']!='1/1':title+='　（'+f['part']+'）'
    names=[pid]+([greek[f['id']]] if f['id'] in greek else [])
    names+= [aligned[m]['段落'] for m in f['marks'] if m in aligned]
    refs=list(dict.fromkeys(names))
    batch=list(dict.fromkeys(cuts(n)for n in refs))
    targets={}
    for n in sorted(refs,key=lambda s:int(s[1:])):
        first=cuts(n)[1]
        targets.setdefault(first,[]).append([n,byid[n]['首书签']])
    page_id=('FIRST','MAIN','DL22-A','DL22-B')[f['source']]+'-'+str(f['page']).zfill(3)
    return dict(id=f['id'],key=f['key'],name=name,title=title,note=hint,kind=kind,chapter=row['ch'],orig=f['label'],
                printed=f['printed'],page=f['page'],source=books[f['source']]['file'],part=f['part'],en=f['caption'],
                pid=pid,mark=row['首书签'],page_id=page_id,refs=refs,cuts=batch,targets=targets,prompt=f['check'],method=f['method'],
                zh_excerpt=byid[greek.get(f['id'],pid)]['中文译文'],search=f['reading'],paints=f['paints'])

fonts=[TTFont(path)for path in (IPA,CN)]
widths=[]
for face in fonts:
    upm=face['head'].unitsPerEm
    widths.append({chr(cp):face['hmtx'][glyph][0]/upm for cp,glyph in face.getBestCmap().items()})
@lru_cache(None)
def advance(c):
    for m in widths:
        if c in m:return m[c]
    return .62
def width(s,em):return sum(advance(x) for x in s)*em
def lines(s,em,limit):
    line=''
    for word in re.findall(r"[a-zA-Z0-9][a-zA-Z0-9.\-]*|.",s):
        if line and width(line+word,em)>limit-10 and word[0] not in '），。！？、：”》】〕；':
            if line[-1] in '（“《【〔':
                yield line[:-1].rstrip()
                line=line[-1]
            else:
                yield line.rstrip()
                line=''
        line+=word
    if line:yield line.rstrip()
def family(embedded):
    result=[]
    for f,n in ((IPA,'SimonCani NPT Main'),(CN,'寒蝉半圆体')):
        loc='url(data:font/otf;base64,'+base64.b64encode(f.read_bytes()).decode()+')' if embedded else f'local("{n}"),url("../{f.name}")'
        result.append('@font-face{font-family:"'+n+'";src:'+loc+' format("opentype")}')
    return ''.join(result)+'''text{font-family:"SimonCani NPT Main","寒蝉半圆体",Georgia,"Microsoft YaHei",sans-serif;white-space:pre;font-kerning:none;font-variant-ligatures:none;font-feature-settings:"liga" 0,"clig" 0,"calt" 0,"mark" 0,"mkmk" 0;direction:ltr;unicode-bidi:bidi-override}
.zh{font-family:"寒蝉半圆体","SimonCani NPT Main",Georgia,"Microsoft YaHei",sans-serif}'''
SHARED=family(False)
def make_text(key,s,x,y,em,attrs=None):
    n=ET.Element(TAG+'text',{'x':num(x),'y':num(y),'font-size':num(em),'data-key':key})
    if attrs:n.attrib.update(attrs)
    n.text=s
    return n
def textpart(src,k0,k1):
    n=ET.Element(TAG+'text',dict(src.attrib))
    n.set('x',' '.join(src.get('x').split()[k0:k1]))
    n.set('data-s',str(int(src.get('data-s'))+k0))
    n.set('data-key','s'+n.get('data-s'))
    n.text=src.text[k0:k1]
    return n
# Layout is in the unscaled PDF coordinate system. A heading is one text node,
# even when its original spelling ran across several separate drawing commands.
VERTICAL_COUNTS={22:11,43:10,45:12,50:10,72:10,80:19,81:24,82:25,144:15,150:10}

def table_headers(i,source,body):
    if i not in VERTICAL_COUNTS and i not in (42,44,204,205,206):return {}
    originals=list(source.iter(TAG+'text'))
    by_start={n.get('data-s'):n for n in body.iter(TAG+'text') if n.get('data-z')}
    def label(k):return by_start[originals[k].get('data-s')]
    def place(k,x,y,em,anchor,role):
        t=label(k)
        for a in ('textLength','lengthAdjust','transform'):t.attrib.pop(a,None)
        t.attrib.update({'x':num(x),'y':num(y),'font-size':num(em),'text-anchor':anchor,'data-head':role})
        return t
    def vertical(k,x,foot,em):
        t=place(k,x,foot,em,'end','column')
        # SVG 1.1 and CSS writing modes for vector editors and browsers.
        t.attrib.update({'writing-mode':'tb','style':'writing-mode:vertical-rl;text-orientation:mixed'})
    def centers(cols,left,step,em,y):
        for j,k in enumerate(cols):place(k,left+(j+.5)*step,y,em if len(label(k).text)<4 else 7.9,'middle','column')
    turned=[]
    for k,t in enumerate(originals):
        if t.get('data-s') not in by_start:continue
        if t.get('transform','').startswith('matrix('):
            a,b,c,d,x,y=map(float,t.get('transform')[7:-1].split())
            if b:turned.append((x,k))
    turned.sort()
    assert len(turned)==VERTICAL_COUNTS.get(i,0),(i,turned)
    if i in (80,81,82,144):
        # Grid lines, not widths of former rotated English strings, set the centers.
        edges=[]
        for p in source.iter(TAG+'path'):
            if not p.get('stroke'):continue
            for row in re.findall(r'M([0-9.]+) ([0-9.]+)L([0-9.]+) ([0-9.]+)',p.get('d')):
                x,y,x2,y2=map(float,row)
                if abs(x-x2)<.01 and abs(y-y2)>(90 if i==144 else 370):edges.append(x)
        groups=[]
        for x in sorted(edges):
            # Page 94 overprints one rule. In 10.9.7 the double rule is a
            # separator, not an extra column.
            if not groups or x-groups[-1][-1]>3:groups.append([])
            groups[-1].append(x)
        assert len(groups)==len(turned)+1,(i,groups)
        foot,em={80:(209.6,11.6),81:(208.4,11.6),82:(210.6,11.6),144:(338.5,11.25)}[i]
        for (old,k),left,right in zip(turned,groups[:-1],groups[1:],strict=True):
            assert left[-1]<old<right[0],(i,k,old)
            vertical(k,(left[-1]+right[0])/2,foot,em)
        if i in (80,81,82):
            k={80:162,81:56,82:283}[i]
            y=float(source.get('viewBox').split()[1])+17
            place(k,float(label(k).get('x')),y,11.85,'start','title')
        if i==144:
            for k,y in zip((15,16,18,19,20,21),(356.6,375.4,394.6,413.6,432.2,449.9)):
                place(k,209.6,y,11,'end','row')
        elif i==80:
            for k in (163,164,167,169,171,173,174,175,177,178,179,180,181,183,184,185,187,189):
                y=float(label(k).get('y'))
                # A class code may be part of the same original text run or
                # continue in a second one. Keep the parenthesized IPA intact.
                right=143.5 if '(' in originals[k].text else 163.6
                place(k,right,y,10.5,'end','row')
    elif i in (43,50,72,150):
        left,right,width,top={43:(128.547,343.391,95.846,322.33),50:(60.31,169.304,99.84,498.353),
            72:(111.592,245.996,99.84,237.948),150:(124.551,258.955,99.84,162.904)}[i]
        for j,(_,k) in enumerate(turned):
            vertical(k,(left if j<5 else right)+(j%5+.5)*width/5,top-5,11.3)
        # The height scale is repeated beside each diagram. Align all six names.
        if i==43:
            for start,x in ((0,296.3),(77,296.9)):
                for k in range(start,start+6):place(k,x,float(label(k).get('y')),9.6,'end','row')
        else:
            offset=0 if i==50 else 2
            for k in (0,4,5,6,7,8):
                place(k+offset,right+width+12,top+width*((0 if not k else k-3)+.5)/6+3.25,9.65,'start','row')
    elif i==22:
        for (_,k),cx in zip(turned,[178.8,208.4,239.36,271.65,303.94,335.4,366.0,395.83,424.82,453.8,482.64],strict=True):
            vertical(k,cx,635.3,9.1)
        for k in (0,5,10,12,13,18,23,26):
            y=float(originals[k].get('transform')[7:-1].split()[-1])
            place(k,158.6,y,9.3,'end','row')
    elif i==45:
        for j,(_,k) in enumerate(turned):
            vertical(k,168.033+(j+.5)*14.584,319,9.55)
    elif i==44:
        # These wide cells have room for a whole horizontal term. Keep the
        # two sets of place names distinct and center each name once.
        centers((21,23,25,27,29,40,31,33,34,36,38),151.3,34.29,10.2,208.3)
        centers((0,2,4,6,19,8,10,12,13,15,17),151.2,34.29,10.2,507.65)
    elif i in (204,205,206):
        # Leave room for the top strokes of 共鸣 inside the original crop.
        k,cx,y={204:(0,291.43,634.75),205:(79,232.64,310.0),206:(88,215.16,120.6)}[i]
        place(k,cx,y,11.25,'middle','title')
    elif i==42:
        place(247,307,117.9,11.45,'middle','title')
        place(249,307,129.8,9.5,'middle','title')
        centers((224,237,238,239,240,241,242,243,244,245,246),126.1,37.25,9.5,161.15)
    return {int(n.get('data-s')):('直立竖排列头' if n.get('writing-mode')else
            '横排列头' if n.get('data-head')=='column'else
            '图内标题留边' if n.get('data-head')=='title'else '行头对齐')
            for n in by_start.values() if n.get('data-head')}

def render_body(i,source,edits):
    body=svg(svgxml(source))
    rows=[]
    for k,t in enumerate(list(body.iter(TAG+'text'))):
        seq=int(t.get('data-s'))
        m=edits.get((i,k))
        if m is None:
            t.set('data-key','s'+str(seq))
            continue
        lo,hi,txt,why,space=m
        nodes=[]
        if lo:nodes.append(textpart(t,0,lo))
        em=float(t.get('font-size'))
        positions=list(map(float,t.get('x').split()))
        first=lo
        while first<hi-1 and t.text[first].isspace():first+=1
        start=positions[first]
        end=positions[hi] if hi<len(positions)else positions[-1]+advance(t.text[-1])*em
        room=space or max(end-start,1.4)
        if txt:
            attrs={k:v for k,v in t.attrib.items() if k in ('fill','transform')}
            if i in (171,172) and not t.get('transform'):room=min(room,figs[i]['box'][2]-start-3)
            if i in (205,206) and 'voices' in why:room=min(room,figs[i]['box'][2]-start-3)
            if (i,k) in {(6,2),(7,1),(7,2),(45,7),(45,23)}:
                extra=30-room
                start-=max(0,extra/2) if i!=45 else 0
                room=30
            if i==176:room=(272 if k in [0,5,10,15]else 292)-start
            if i in (204,205,206) and why.startswith('纵轴'):start-=1.5
            em2=em*(.84 if i in (171,172) else .89)
            if len(txt)==1:room=max(room,em2*.88)
            if i==206 and k==40:
                # The separate falsetto mark at the far right stays at the original anchor.
                room=450-start

            ratio=min(1,(room-.2)/max(width(txt,em2),.1))
            assert ratio>0,(i,k,txt,room)
            if ratio<1:
                attrs['textLength']=num(room-.2)
                attrs['lengthAdjust']='spacingAndGlyphs'
            if not any(ord(c)>=0xe000 and ord(c)<0xf900 or ord(c)>0xffff for c in txt):attrs['class']='zh'
            if i==44 and k in (8,9,17,18,19,20,261,264,267,270,276,287):
                attrs['font-style']='italic'
            y=float(t.get('y'))
            if why.startswith('纵轴'):
                y+= -2.15 if txt=='声' else 2.15
                if txt=='声':start-=.48
            n=make_text('t'+str(seq+lo),txt,start,y,em2,attrs)
            n.set('data-s',str(seq+lo))
            n.set('data-z','1')
            nodes.append(n)
        else:ratio=0
        if hi<len(t.text):nodes.append(textpart(t,hi,len(t.text)))
        node=t.getparent()
        ix=node.index(t)
        node.remove(t)
        for j,n in enumerate(nodes):node.insert(ix+j,n)
        rows.append((seq+lo,seq+hi-1,t.text[lo:hi],txt,why,round(ratio,3)))
    for n in list(body):
        if n.tag in (TAG+'title',TAG+'style'):body.remove(n)
    for g in reversed(list(body.iter(TAG+'g'))):
        if not len(g):g.getparent().remove(g)
    headers=table_headers(i,source,body)
    if headers:
        rows=[(a,b,o,z,why+' · '+headers[a],1.0) if a in headers else (a,b,o,z,why,ratio)
              for a,b,o,z,why,ratio in rows]
    return body,rows

def sheet(meta,body):
    _,_,w,h=map(float,body.get('viewBox').split())
    scale=min(1.65,422/w) if w<422 else 1
    if meta['kind']=='ornament':scale=1
    inner=max(w*scale,422)
    full=inner+40
    label=list(lines(meta['title'],13.25,inner))
    notes=list(lines(meta['note'],10.5,inner))
    top=32+19*len(label)
    bottom=top+scale*h
    total=bottom+30+(len(notes)*16+16 if notes else 0)
    outer=ET.Element(TAG+'svg',{'width':num(full)+'pt','height':num(total)+'pt','viewBox':f'0 0 {num(full)} {num(total)}',
                    '{http://www.w3.org/XML/1998/namespace}space':'preserve'},nsmap={None:NS})
    ET.SubElement(outer,TAG+'title').text=meta['title']
    ET.SubElement(outer,TAG+'rect',width=num(full),height=num(total),fill='#ffffff')
    for j,txt in enumerate(label):
        outer.append(make_text('caption'+str(j),txt,20,26+19*j,13.25,{'fill':'#142c31','data-z':'1'}))
    body.set('width',num(w*scale))
    body.set('height',num(h*scale))
    body.set('x',num((full-w*scale)/2))
    body.set('y',num(top))
    body.set('overflow','hidden')
    body.set('data-art','1')
    outer.append(body)
    if notes:
        ET.SubElement(outer,TAG+'path',d='M20 '+num(bottom+12)+'h'+num(inner),stroke='#b8c6c0',**{'stroke-width':'.5'})
        for j,txt in enumerate(notes):
            outer.append(make_text('note'+str(j),txt,20,bottom+29+16*j,10.5,{'fill':'#303e41','data-z':'1'}))
    footer=f"第 {meta['chapter']} 章　·　{meta['pid']}　·　书页 {meta['printed']}　·　{meta['id']}"
    outer.append(make_text('source',footer,20,total-10,8,{'fill':'#4d716f'}))
    return outer


def xmlstyle(s,css):
    return s.replace('>','><style>'+css+'</style>',1)

def audit_body(art,before,maps,base):
    # Every original code point is either preserved at its original position or in an explicit translation range.
    original={}
    x0={}
    for t in before:
        offset=int(t.get('data-s'))
        for k,(c,x) in enumerate(zip(t.text,t.get('x').split())):
            n=offset+k
            original[n]=c
            x0[n]=(x,t.get('y'),t.get('transform'))
    seen=set()
    for start,end,old,zh,why,r in maps:
        block=set(range(start,end+1))
        assert seen.isdisjoint(block) and ''.join(original[m] for m in sorted(block))==old
        seen.update(block)
    for t in art.iter(TAG+'text'):
        if t.get('data-z'):continue
        start=int(t.get('data-s'))
        pos=t.get('x').split()
        assert len(t.text)==len(pos)
        for k,c in enumerate(t.text):
            n=start+k
            assert n not in seen and c==original[n] and x0[n]==(pos[k],t.get('y'),t.get('transform')),(base,n)
            seen.add(n)
    assert seen==original.keys(),base

def compile_all():
    with zipfile.ZipFile(SRC/'NPT-English-Figures.zip') as z:
        assert z.read('figures.tsv')==(SRC/'figures.tsv').read_bytes()
        docs=[svg(z.read('SVG/'+f['id']+'.svg')) for f in figs]
    objects=[list(d.iter(TAG+'text'))for d in docs]
    rules=translations(figs,objects,aligned,cells,tab(HERE/'zh-14-voices.tsv'))
    aliases={}
    for row in tab(HERE/'glyphs.tsv'):
        if row['display_code']:
            c=chr(int(row['display_code'][2:],16))
            if row['status']=='print-variant' and re.fullmatch(r'U\+[0-9A-Fa-f]+',row['text_codes']):
                aliases[c]=chr(int(row['text_codes'][2:],16))
            if a:=re.search(r'斜体[大小]写 · (.) \+ ss04',row['chart_notes']):aliases[c]=a[1]
    aliases['\U000f02ac']='L'
    def readable(s):return ''.join(aliases.get(c,c)for c in s)
    records=[]
    ledger=[]
    wordlist=[]
    links=defaultdict(list)
    for i,f in enumerate(figs):
        m=metadata(i,f)
        key=m['id']
        body,maps=render_body(i,docs[i],rules)
        audit_body(body,objects[i],maps,key)
        m['labels']=sum(bool(r[3]) for r in maps)
        m['origins']={str(row[0]):readable(row[2]) for row in maps if row[3]}
        # A label can cover discontiguous source runs. The TSV and the editor
        # both point back to the single editable object for that heading.
        targets={}
        for start,end,old,zh,why,scale in maps:
            if zh:targets[start]='t'+str(start)
            elif why.startswith('同列并入 t'):
                ref=why.removeprefix('同列并入 ')
                targets[start]=ref
                m['origins'][ref[1:]]+=readable(old)
        m['nText']=len(list(body.iter(TAG+'text')))
        m['status']=('图内中译' if m['labels'] else '花饰' if f['kind']=='ornament' else '无字图' if not f['paints'] else
                    '保留调形例句，附句意' if i in (41,185) else '保留音标、例音及图号')
        for start,end,old,zh,why,scale in maps:
            wordlist.append({'图版书签':key,'起始序号':start,'结束序号':end,'对象':targets.get(start,''),
                     '原印':old,'释读参考':readable(old),'中文初译':zh,'来源或合并说明':why,'横向比例':scale})
        m['zh']=svgxml(sheet(m,body))
        for n in list(docs[i]):
            if n.tag==TAG+'style':docs[i].remove(n)
        m['english']=svgxml(docs[i])
        m['shapes']=sorted(set(codes[c]for t in objects[i]for c in t.text if c in codes))
        if i==61:assert len(m['shapes'])==43 and m['nText']==43
        if i==65:assert set(records[61]['shapes']).issubset(m['shapes'])
        for task,b in m['cuts']:links[b].append(m)
        ledger.append({'章':m['chapter'],'图组':m['key'],'分块':m['part'],'英文标号':m['orig'],
           '中文图题或定位题':m['title'],'图版书签':key,'原书页':m['printed'],'PDF 文件页':m['page'],
           '英文章节或题注':m['en'],'中文段落':m['pid'],'中文书签':m['mark'],
           '同校段号':' '.join(m['refs']),'精校批次':' '.join(t+'.'+b for t,b in m['cuts']),
           '图内处理':m['status'],'中译标注数':m['labels'],'图内文字对象数':m['nText'],
           '中文图注或正文节选':m['note'],'核对要点':m['prompt'],'后续排版建议':m['method'],
           '中文可编辑图':'SVG/'+key+'.svg','编辑入口':NAME+'.html#'+key,
           '中文对读':f"../NPT-ZH-{m['chapter']}.html#{m['mark']}",'精校状态':'初译，待随章精校'})
        records.append(m)
    batches=[]
    for t,c in tasks:
        a,b=c[:2]
        cards=links.get(a,[])
        batches.append({'任务':t,'首段':a,'末段':b,'图块数':len(cards),'图版书签':' '.join(x['id']for x in cards),
                '编辑入口':NAME+'.html#batch-'+a if cards else '','随段核对':'图题、表头、图内字、音标、图注、正文互引' if cards else ''})
    assert len(records)==303 and len(batches)==185
    assert set(r['图版书签'] for r in ledger)=={m['id']for items in links.values()for m in items}
    data=dict(records=records,batches=[(t,c[0],c[1])for t,c in tasks if links.get(c[0])],codes=codes)
    return data,{'figures.tsv':tsv(ledger),'labels.tsv':tsv(wordlist),'batches.tsv':tsv(batches)}

def build():
    data,tsvs=compile_all()
    OUT.mkdir(exist_ok=True)
    for name,b in tsvs.items():(OUT/name).write_bytes(b)
    h=read(HERE/'zh_plates.template.html')
    assert h.count('@@FONTS@@')==h.count('@@BOOK@@')==1
    h=h.replace('@@FONTS@@',family(True)).replace('@@BOOK@@',serialize(data))
    HTML.write_text(h,encoding='utf8',newline='\n')
    with zipfile.ZipFile(ZIP,'w',compression=zipfile.ZIP_DEFLATED)as z:
        def add(name,raw):
            zi=zipfile.ZipInfo(name,(2027,1,2,0,0,0))
            z.writestr(zi,raw,compress_type=zipfile.ZIP_DEFLATED)
        add('说明.txt',('\ufeffSimonCani / NPT · E03 中文可编辑图版初译\r\n\r\n'
            '整包解压。SVG 按三卷英文母稿的图版书签命名，图题、标注、音标、图下注释是文字对象，线条是矢量路径。'
            '若软件不能加载相对路径字体，请安装包内的 SimonCani-NPT-Main.otf 和 ChillRoundM.otf。图中原书私用码依赖主字体。\r\n'
            '中文窄列名用直立竖排，一个列名选一次即可整体编辑。请使用支持 SVG 竖排的浏览器或编辑器查看。\r\n'
            'figures.tsv 查图题、书签和段落。labels.tsv 对照图内中译和原印文字，同列的原印片段共用对象编号。batches.tsv 按精校批次检索。\r\n'
            '同目录外的 NPT-Chinese-Figures.html 内嵌字体，可离线编辑、改位置、保存全部修改和导出单图。'
            '全套为初译。课堂或出版使用前仍须核对原稿与使用权限。\r\n').encode())
        for name,b in tsvs.items():add(name,b)
        for file in (IPA,CN,CN.parent/'OFL.txt'):add(file.name,file.read_bytes())
        for m in data['records']:add('SVG/'+m['id']+'.svg',xmlstyle(m['zh'],SHARED))
    return data

def check(data=None):
    html=read(HTML)
    info=json.loads(html.split('<script type="application/json" id="book">')[1].split('</script>')[0])
    if data is None:
        model,tsvs=compile_all()
        assert json.loads(serialize(model))==info
        assert read(HERE/'zh_plates.template.html').replace('@@FONTS@@',family(True)).replace('@@BOOK@@',serialize(info))==html
        for n,b in tsvs.items():assert (OUT/n).read_bytes()==b
    records=info['records']
    grid=tab(OUT/'figures.tsv')
    batch=tab(OUT/'batches.tsv')
    labels=tab(OUT/'labels.tsv')
    assert len(grid)==len(records)==303 and len({r['id']for r in records})==303
    counts=Counter()
    missing=set()
    with zipfile.ZipFile(ZIP)as z:
        assert z.testzip() is None and len(z.namelist())==310
        for f in [CN,IPA]:
            assert z.read(f.name)==f.read_bytes() and base64.b64encode(f.read_bytes()).decode() in html
        for n in ['figures.tsv','labels.tsv','batches.tsv']:assert z.read(n)==(OUT/n).read_bytes()
        for i,(r,g,f) in enumerate(zip(records,grid,figs)):
            assert g['图版书签']==r['id']==f['id'] and r['mark'] in aligned and (W/f"NPT-ZH-{r['chapter']}.html").exists()
            assert r['chapter']==aligned[r['mark']]['ch'] and r['pid']==aligned[r['mark']]['段落']
            assert cs(r['title']) and r['cuts'] and set(r['refs'])<=byid.keys()
            assert g['精校状态']=='初译，待随章精校'
            assert set(r['targets'])==set(t[1]for t in r['cuts'])
            for b,targets in r['targets'].items():
                for ref,mark in targets:assert cuts(ref)[1]==b and aligned[mark]['段落']==ref
            article=z.read(g['中文可编辑图']).decode()
            assert article==xmlstyle(r['zh'],SHARED)
            doc=svg(article)
            assert not doc.findall('.//'+TAG+'image')
            en=svg(r['english'])
            assert sum(len(n.text)for n in en.iter(TAG+'text'))==r['paints']
            art=next(doc.iterfind(TAG+'svg'))
            assert art.get('viewBox')==en.get('viewBox')
            for tag in ('path','rect','linearGradient','clipPath'):
                assert [t.attrib for t in art.iter(TAG+tag)]==[t.attrib for t in en.iter(TAG+tag)],(i,tag)
            counts['source_prints']+=r['paints']
            counts['figure_paths']+=sum(1 for t in art.iter(TAG+'path'))
            nodes=list(doc.iter(TAG+'text'))
            assert len(nodes)==len({n.attrib['data-key']for n in nodes})
            chnodes=[t for t in art.iter(TAG+'text')if t.get('data-z')]
            assert len(chnodes)==r['labels']
            # Keep the proof in the editor and the exported SVG identical.
            cols=[t for t in chnodes if t.get('data-head')=='column']
            verts=[t for t in cols if t.get('writing-mode')=='tb']
            rows=[t for t in chnodes if t.get('data-head')=='row']
            assert len(verts)==VERTICAL_COUNTS.get(i,0),(i,len(verts))
            assert len(cols)=={42:11,44:22}.get(i,len(verts))
            assert all(not t.get('transform') and not t.get('textLength') for t in chnodes if t.get('data-head'))
            assert all(t.get('text-anchor')=='end' and 'vertical-rl' in t.get('style','') for t in verts)
            assert len(set((t.get('x'),t.get('y')) for t in cols))==len(cols)
            assert not any(t.get('transform','').startswith('matrix(') and
                           float(t.get('transform').split()[1]) for t in chnodes)
            if i in (80,81,82,144):
                assert not any(t.text.strip() in {'r.','圆唇'} for t in art.iter(TAG+'text'))
                for t in verts:
                    old=r['origins'][t.get('data-s')].strip()
                    if re.search(r' (?:r|roun|round|rounded)\.?$',old,re.I):assert t.text.endswith('圆唇'),(i,old)
            if i==81:assert {'舌尖硬腭圆唇','软腭化舌尖龈后圆唇'}<={t.text for t in verts}
            if i==82:assert '小舌龈后化软腭圆唇' in {t.text for t in verts}
            if i==144:
                assert [t.text for t in sorted(rows,key=lambda t:float(t.get('y')))]==['狭音','半狭音','近音','半近音','半边音','高元音音素']
                assert len({t.get('x') for t in rows})==1 and all(t.get('text-anchor')=='end' for t in rows)
            counts['vertical_headers']+=len(verts)
            counts['blocks_with_vertical_headers']+=bool(verts)
            counts['translated_labels']+=len(chnodes)
            counts['text_objects']+=len(nodes)
            counts['inside_objects']+=r['nText']
            counts['inside_translated_blocks']+=bool(chnodes)
            for n in nodes:
                assert n.text and float(n.get('font-size'))>0
                missing.update(c for c in n.text if c not in widths[0] and c not in widths[1])
            if i==61:assert set(r['shapes'])=={codes[c]for n in art.iter(TAG+'text')for c in n.text} and len(r['shapes'])==43
            if i==42:assert any(n.text=='ʊ'and n.get('data-s')=='2421'for n in art.iter(TAG+'text'))
            if i in (205,206):
                for v in tab(HERE/'zh-14-voices.tsv'):
                    if v['图号']==r['orig']:assert v['中文'] in ''.join(n.text for n in chnodes)
    assert not (missing-{'ā','ǎ'}),missing
    origins=defaultdict(str)
    for row in labels:
        if row['对象']:origins[row['图版书签'],row['对象']]+=row['释读参考']
    assert origins=={(r['id'],'t'+k):v for r in records for k,v in r['origins'].items()}
    assert counts['source_prints']==54838
    assert counts['translated_labels']==sum(bool(row['中文初译'])for row in labels)
    assert {m for b in batch for m in b['图版书签'].split()}==set(r['id']for r in records)
    summary={'scope':'E03 · 现有第 0–14、22 章所含图表，待逐章精校','blocks':len(records),
       'groups':len(set(r['key']for r in records)),'chapters':dict(sorted(Counter(r['chapter']for r in records).items())),
       'by_type':dict(Counter(r['status']for r in records)),'batch_total':len(batch),
       'batches_with_figures':len(info['batches']),'label_ranges':len(labels),**counts,
       'pinyin_system_fallback':sorted(missing),'note':'图中原字按绘制序号逐一核对保留与替换范围。已核同列合并、竖排列名、英中路径和视框、SVG、ZIP、字形、书签和精校批次。初译未作逐章终审。',
       'sha256':{p.name:digest(p.read_bytes())for p in [HTML,ZIP,OUT/'figures.tsv',OUT/'labels.tsv',OUT/'batches.tsv']}}
    result=json.dumps(summary,ensure_ascii=False,indent=2)+'\n'
    if data is None:assert (OUT/'checks.json').read_text('utf-8')==result
    else:(OUT/'checks.json').write_text(result,encoding='utf-8',newline='\n')
    print(result[:result.index('"sha256"')])
if __name__=='__main__':
    parser=argparse.ArgumentParser()
    mode=parser.add_mutually_exclusive_group(required=True)
    mode.add_argument('--check',action='store_true')
    mode.add_argument('--build',action='store_true')
    opt=parser.parse_args()
    check(build()if opt.build else None)


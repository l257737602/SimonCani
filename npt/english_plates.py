"""Rebuild English figure inventory and a separately editable facsimile. No source writes."""
import csv, json, re, math, sqlite3, hashlib
from pathlib import Path
from contextlib import ExitStack, closing
from collections import Counter, defaultdict

import pypdfium2 as pdfium
import transcribe as first
import main_transcribe as main
import dead_languages as dead
from scan import WORK, PDFS
from reading import printed_page

HERE = Path(__file__).resolve().parent
OUT = WORK / 'english'
FONT = WORK/'SimonCani-NPT-Main.otf'
VOL = ['First','Main','22']
KEY = ['FIRST','MAIN','DL22']
RAW = ['FIRST','MAIN','DL22-A','DL22-B']
CH = ['0–6','7–14','22']
SH = json.loads((WORK/'shapes.json').read_text('utf-8'))
WIDTH = [s['width']/1000 for s in SH]
ABBREV = {(1,23):'§7.32',(1,24):'§7.32',(1,51):'§8.21',(1,56):'8.11',(1,60):'§8.30',
          (1,166):'§11.22',(1,167):'§11.22',(1,171):'12.1',(2,20):'§22.34',(0,43):'2.11'}
NAMES = {'§7.32':'Comparison with the main non-IPA symbols used in Romance studies',
         '§8.21':'Vocoids and their language examples','§8.30':'canIPA vocoids and corresponding offIPA symbols',
         '§11.22':'Symbols for classes of phones','§22.34':'Ancient Greek letters, transliterations and pronunciations'}
def readrows(p):
    with p.open(encoding='utf-8-sig',newline='') as f:
        return list(csv.DictReader(f,delimiter='\t'))
def table(p,rows):
    with p.open('w',encoding='utf-8-sig',newline='') as f:
        wr=csv.DictWriter(f,fieldnames=list(rows[0]),delimiter='\t',lineterminator='\n')
        wr.writeheader()
        wr.writerows(rows)
def dbopen():
    db=sqlite3.connect((WORK/'pages.sqlite').as_uri()+'?mode=ro',uri=True)
    db.row_factory=sqlite3.Row
    return db
def pageinfo(d,p):
    if d==0:
        return 0,p,(['封面','V','VI','VII','VIII','IX','X','XI','XII','XIII'][p-1] if p<=10 else str(p-10))
    if d==1:return 1,p,str(printed_page(p))
    return 2,(p if d==2 else p+26),str(438+(p if d==2 else p+26))
def pid(d,p):return f'{RAW[d]}-{p:03}'
def seqs(s):
    for a,b in re.findall(r'(\d+)-(\d+)',s):
        yield from range(int(a),int(b)+1)
def safe(s):return re.sub(r'\s+',' ',s).strip()
def method(k,role,src):
    if role=='ornament':return '保留原图','章节花饰，保留位置与印形'
    if role=='unlabelled':return '保留原图','图内无文字，图题在原页单独编辑'
    if role=='table' or k in {'6.2','7.1','7.3','7.4','10.1','11.12'}:
        return '重排表格','核对行列、合并格、字体和上下标'
    if k.startswith(('12.','13.')) or k in {'2.10','6.17','6.18','6.19','6.20','6.21','14.1','14.2','14.8'}:
        return '重绘曲线＋另加中文图例','保留线型、起止、箭头及音节对应'
    if k.startswith('14.9.'):
        return '保留原图＋另加中文图例','逐项核对声质、标度、音标和人物顺序'
    if src==2 or k.startswith(('8.','9.','10.','4.','6.','11.','14.')) or k in {'5.1','7.2'}:
        return '保留原图＋另加中文图例','保留音标、图号、指示线和定位关系'
    return '保留原图＋另加中文图例','核对标签、图例、缩写和文内互引'
def title_map(rs):
    result={}
    for i,x in enumerate(rs):
        if x['role']!='caption':continue
        caption=x['reading'] or x['text']
        for r in rs[i+1:]:
            if r['role']!='continue':break
            caption+=('' if caption.endswith('-') else ' ')+(r['reading'] or r['text'])
        if m:=re.match(r'^(?:fig|f)\s*(\d+(?:\s*\.(?:\d+|[ABC]))*)',caption,flags=re.I):
            result[m[1].replace(' ','')]=(safe(caption),x['bookmark'])
    return result
def getbox(db,d,p,q):
    ranges=list(seqs(q))
    geo=[(r['seq'],r['x'],r['y'],r['em'],WIDTH[r['sid']]) for r in db.execute(
        'select seq,x,y,em,sid from evidence where doc=? and page=? order by seq',(d,p))]
    pts=[geo[j] for j in ranges]
    return (max(0,math.floor(min(x for i,x,y,u,z in pts)-5)),
            max(0,math.floor(min(y-u*.35 for i,x,y,u,z in pts)-3)),
            min(595,math.ceil(max(x+u*z for i,x,y,u,z in pts)+5)),
            min(842,math.ceil(max(y+u*.88 for i,x,y,u,z in pts)+3)))
def inventory(db):
    catalog=[]
    with ExitStack() as stack:
        pdfs={i:stack.enter_context(pdfium.PdfDocument(str(PDFS[i]))) for i in dead.IDS}
        _,_,dp=dead.transcribe(pdfs)
    for vi,lookup in enumerate((first.PLATES,main.PLATES,dp)):
        rs=readrows(WORK/f'NPT-{VOL[vi]}.tsv')
        captions=title_map(rs)
        native=defaultdict(list)
        for r in rs:
            if r['role'] in ('cell','notation'):native[int(r['pdf_page'])].append(r)
        found=set()
        names={}
        for x in rs:
            if x['role']=='section' and vi==2:
                names['§'+dead.SECTION.match(x['text'])[1]]=re.split(r' \((?!(?:Italian|Old|Ancient)\))| had |, ',x['reading'])[0][:90]
        for r in rs:
            q=int(r['pdf_page'])
            d,p,printed=dead.source(q) if vi==2 else (vi,q,pageinfo(vi,q)[2])
            if r['role']=='plate':
                i=(q,int(r['first_seq']) if r['first_seq'] else r['bookmark'].split('_',2)[2])
                end,box,name=lookup[i]
                found.add(i)
                k=name.split(' (')[0]
                raw=[r]
                kind='unlabelled' if not r['seq_ranges'] else 'plate' if r['text'].strip() else 'ornament'
            elif r['role'] in ('cell','notation') and native.get(q):
                raw=native.pop(q)
                name=k=ABBREV[vi,q]
                box=getbox(db,d,p,','.join(y['seq_ranges'] for y in raw))
                kind='table'
            else:continue
            mark=r['bookmark']
            rule,check=method(k,kind,vi)
            if k=='10.1':check+='。沿用三页可编辑表，603 个非空格，去重 567 个位置'
            if k=='2.11':check+='。原稿 14 行，含字位标示、句子与单词示例'
            if k=='§22.34':check+='。原稿 20 行 6 列，104 个非空格'
            if k in ('8.12','8.15'):check+='。过渡 43 处，保留原文 42 的计数及同形异位'
            if k=='4.7' and vi==1:check+='。原书编号 4.7，按第 14 章原位保留'
            if vi==2:check+='。核对上下卷原页及同一语言的续图'
            if k.startswith('Tonetics'):k='Tonetics'
            cap,locator=captions.get(k,('', ''))
            if not cap:cap=names.get(k) or NAMES.get(k) or ('Section ornament' if kind=='ornament' else 'Uncaptioned illustration')
            if k=='§2.12':cap='§2.12 · Unnumbered diagram of vocoids'
            if k=='§10.6.5.2':cap='§10.6.5.2 · Laryngeal approximant'
            if kind=='ornament':cap,locator='Section ornament',''
            if k.startswith('§') and not locator:
                loc=next((x for x in rs if x['role']=='section' and x['text'].startswith(k[1:]+'. ')),None)
                locator=loc['bookmark'] if loc else ''
            ranges=','.join(y['seq_ranges'] for y in raw)
            group=KEY[vi]+' '+(('ornament '+mark) if kind=='ornament' else k)
            txt=safe(' | '.join(y['text'] for y in raw))
            catalog.append(dict(id=mark,group=group,label=name,kind=kind,volume=VOL[vi],source=d,
                                page=p,printed=str(printed),book_page=q,caption=cap,caption_ref=locator,
                                ranges=ranges,box=list(box),marks=[y['bookmark']for y in raw if y['bookmark']],
                                text=txt,reading=safe(' | '.join(y['reading'] for y in raw)),
                                method=rule,check=check,paints=len(list(seqs(ranges)))))
        assert found==set(lookup) and not native,(set(lookup)-found,native.keys())
        assert not set(captions)-{it['group'].split(' ')[-1] for it in catalog if it['volume']==VOL[vi]},set(captions)-{it['label'] for it in catalog}
    assert len(catalog)==303 and len({a['id']for a in catalog})==303
    groups=defaultdict(list)
    for a in catalog:groups[a['group']].append(a)
    for i,group in enumerate(groups.values(),1):
        for j,a in enumerate(group,1):
            a['key']=f'EN{i:03}'
            a['part']=f'{j}/{len(group)}'
    return catalog
def ledger(records,verified=False):
    def row(r):
        return {'图组':r['key'],'原编号':r['group'],'分块':r['part'],'来源':PDFS[r['source']].name,
                '文件页':r['page'],'书页':r['printed'],'英文卷':r['volume'],'卷内页':r['book_page'],
                '书签':r['id'],'图题或条目':r['caption'],'题注定位':r['caption_ref'],
                '类型':r['kind'],'中文处理建议':r['method'],'需复核':r['check'],
                '原页范围_pt':','.join(map(str,r['box'])),'全部书签':' '.join(r['marks']),
                '绘制序号':r['ranges'],'字符绘制数':r['paints'],'图内文字':r['text'],'检索串':r['reading'],
                '英文图稿':'SVG/'+r['id']+'.svg','英文核验':('矢量图，无排印文字' if not r['paints'] else '文字与源序号已核') if verified else '待核',
                '中文图版':'../chinese/NPT-Chinese-Figures.html#'+r['id']}
    table(OUT/'figures.tsv',[row(r) for r in records])
    (OUT/'inventory.json').write_text(json.dumps(records,ensure_ascii=False,indent=1),encoding='utf-8')
    print('Inventory:',len(records),len({r['key'] for r in records}),Counter(r['kind'] for r in records),sum(r['paints']for r in records),flush=True)
def collect():
    OUT.mkdir(exist_ok=True)
    for d,meta in enumerate(json.loads((WORK/'books.json').read_text('utf-8'))):
        assert hashlib.sha256(PDFS[d].read_bytes()).hexdigest()==meta['sha256']
    with closing(dbopen()) as db: ledger(inventory(db))
if __name__=='__main__':collect()

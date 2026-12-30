"""Verify the compiled NPT fonts and recover local spellings from the book.
The ID of each example refers to the document, page and first paint, with
a separate row for every paint including the one discarded line-end hyphen.
"""
from collections import defaultdict,Counter
import base64,io,json,sqlite3
from urllib.parse import quote
from PIL import ImageChops
import pypdfium2 as pdfium
from fontTools.ttLib import TTFont
from plan import Plan,OUT,WORK,ROOT,PDFS,pool,u,sha,read
from catalog import tsv,packed
from match import image,outlines
from snippets import firsts
import print_map as pm

FONT=OUT/'SimonCani-NPT.otf'
DOCS=['FIRST','MAIN','22A','22B']
PREVIOUS={695:'η',996:'χ',1006:'ы',1503:'σ',3151:'ἵ',137:'o',91:' '}
SIGNS={3108:'重音符，向右下',3109:'曲折号',3110:'锐音符，向右上',
       3121:'柔气符',3122:'粗气符',3123:'锐音符',3125:'重音符',3126:'曲折号'}
MIXED={2334:'fall',2340:'dog',2345:'play',2351:'tomorrow'}
EXCEPTION=(2,21,659)
REVIEW={(1,86,3072):'chéri',(1,86,3094):'géiso'}
DEMO=set().union(*pm.DEMO)
LETTERS=set(pm.GREEK)|pm.CYR.keys()
SELECTED=DEMO|LETTERS
def codes(text):
    return packed(u(ord(ch)) for ch in text)

def compare(p):
    """Fixed origin. Never reposition one of two superposed marks."""
    font=TTFont(FONT)
    cmap=font.getBestCmap()
    master=dict(outlines(FONT))
    scores={}
    for s in sorted(pm.ALL):
        cp=p.rows[s]['cp']
        width,ops=master[cmap[cp]]
        ref=p.shapes[s]
        assert width==ref['width'] and cp==pm.slot(s)
        # Both canvases include the left side bearing. Retain overhangs,
        # ascenders, descenders and the full width of the 2165-unit flourish.
        dims=(max(850,width//2+200),880)
        a,b=[image(o,.5,dims,origin_x=width/2).convert('L') for o in (ref['ops'],ops)]
        for mask in [a,b]:
            x0,y0,x1,y1=mask.getbbox()
            assert 0<x0<x1<dims[0] and 0<y0<y1<dims[1]
        scores[s]=1-ImageChops.difference(a,b).histogram()[255]/(a.histogram()[255]+b.histogram()[255])
        assert scores[s]>.93,(s,scores[s])
    print('Print glyphs',len(scores),'mean',round(sum(scores.values())/len(scores),5),
          'min',min(scores,key=scores.get),round(min(scores.values()),5))
    return scores

def form_index(p,scores):
    forms=[];slots=[]
    starts=firsts()
    for s in sorted(pm.TEXT):
        row=p.rows[s];cp=row['cp'];txt=pm.TEXT[s]
        tag=pm.tag_for(s)
        feature=tag+'=1' if tag else ''
        style=pm.ROLE[s]
        use=('Arial 字体样式' if s in pm.COVER else '装饰图形' if s==1587 else
             '待核原文' if 2138<=s<=2144 else '字母与样式集' if tag else
             '标准码位' if s in pm.PUBLIC else '保留文字，另用原形码对照')
        sources=p.by[s]
        mismatched=sum(v['count'] for v in sources if txt!=v['raw'])
        forms.append([s,style,use,txt,codes(txt),feature,u(cp),row['source'],p.shapes[s]['width'],
                      f'{scores[s]:.5f}' if cp else '',len(sources),sum(v['count'] for v in sources),mismatched,
                      f'work/scope.html#{s}'])
        for v in sources:
            doc,page,seq,uid,*_=starts[v['uid']]
            assert uid==v['uid'] and doc==v['doc'] and page==v['first']
            slots.append([doc,v['obj'],f"0x{v['code']:02X}",uid,s,pool(v),codes(v['raw']),
                          v['count'],page,seq,style,use,codes(txt),feature,u(cp)])
    assert (len(forms),len(slots),sum(r[7] for r in slots))==(434,2188,200551)
    assert len({tuple(r[:3]) for r in slots})==len(slots)
    tsv('print-forms','shape_id style use text text_codes feature display_code source width dice_500 slots paints different_paints proof',forms)
    tsv('print-slots','doc font_object byte slot_id shape_id font extracted_as paints first_page first_seq style use text_codes feature display_code',slots)

def collect(db):
    """Read the checked language examples, including shared glyphs.
    The four comparisons deliberately mix faces in their first row.
    """
    actual={}
    for r in db.execute("""select * from evidence where
       subset like '%+Diana%' or subset like '%+CirilItalic' or
       subset like '%+ManojManoj' or subset like '%+CarolCarol' or
       subset like '%+ColtoColto' or subset like '%+FridaFrida'
       order by doc,page,seq"""):
        actual[r['doc'],r['page'],r['seq']]=r
    actual[0,30,2354]=db.execute('select * from evidence where doc=0 and page=30 and seq=2354').fetchone()
    assert actual[0,30,2354]['sid']==137
    consumed=set()
    for key in sorted(actual):
        if key in consumed:continue
        d,pg,q=key
        s=actual[key]['sid']
        if s in (91,997):continue
        if (d,pg)==(0,30) and q in MIXED:
            run=[actual[d,pg,i] for i in range(q,q+len(MIXED[q]))]
        else:
            run=[]
            while (d,pg,q+len(run)) in actual:
                r=actual[d,pg,q+len(run)]
                if r['sid']==997 or (r['sid']==91 and (d,pg,r['seq'])!=(2,20,1752)):break
                if run and run[-1]['subset']!=r['subset']:break
                run.append(r)
        assert run
        for r in run:
            item=d,pg,r['seq']
            assert item not in consumed and not r['rotated']
            consumed.add(item)
        yield key,run
    assert {k for k,r in actual.items() if r['sid'] not in (91,997)}<=consumed

def spelling(p,key,run):
    d,pg,q=key
    ss=[r['sid'] for r in run]
    body=list(ss)
    word=lambda s:pm.ALIAS.get(s,chr(p.rows[s]['cp']))
    case='文字';note='';context='';tag=''
    if key==EXCEPTION:
        assert [(r['seq'],r['sid']) for r in run]==list(zip(range(659,669),[472,696,3119,3124,465,974,3115,974,465,466]))
        assert run[6]['x']-run[7]['x']>400 and run[6]['y']-run[7]['y']>14
        body.pop(6)
        case='跨行'
        note='行末 665 的短横只用于换行。连续词保留两侧的两个 γ，先后为 664、666。'
    else:
        assert max(r['y'] for r in run)-min(r['y'] for r in run)<1
    if body[0] in SIGNS:
        s,=body
        return '希腊文','独立附标',SIGNS[s],'','',word(s),'保留原书单列的符号。组合附标需要底字，此处复制原形码。'
    if body[0] in DEMO:
        script='字体比较'
        if (d,pg)==(0,30) and q in MIXED:
            case='混排';context='混合字样'
            note='原文故意逐字换字体。单个样式集无法保留这种混排。'
        else:
            idx=next(i for i,m in enumerate(pm.DEMO) if body[0] in m)
            assert all(s in pm.DEMO[idx] for s in body)
            tag=f'ss{idx+11}';context=pm.NAMES[idx]
            note='只绘制该组例词中使用的 12 个字母。'
    elif body[0] in pm.CYR:
        script='西里尔文';tag='ss09'
        if q in (660,3229) and pg==172:
            note='原例在 П 和 т 之间写 е，按纸面保留 Петр。'
        if 689 in body:note+='斜体 т 外观像拉丁 m，输入保留西里尔字母。'
    else:
        script='希腊文';tag='ss10' if body[0] in pm.UPRIGHT or body[0]==1503 else 'ss09'
        if key in REVIEW:
            case='待核';context=REVIEW[key]
            note='拉丁转写为 '+context+'。字形与通常拼法有出入，这里只列逐形候选，不据此改写原文。'
        elif 3124 in body:
            note+='原书的 θ 采用卷笔字形。'
        elif body==[992,3114,3115,466]:
            note='表中比较普通 σ 与词尾 ς。此处的短横表示词尾，须保留。'
    def letter(s):
        if s in PREVIOUS:return PREVIOUS[s]
        return pm.TEXT[s]
    if body[0]==3134:
        assert key==(2,20,1517) and body==[3134,3135,697]
        assert abs((run[1]['x']-run[0]['x'])*1000/run[0]['em']-89)<.1
        text=pm.EXTRA_CAPITAL+'ι'
        direct=pm.EXTRA_CAPITAL+word(697)
        note='左上气符与曲折号同属大写 Α。前两笔合为 Ἆ，后一笔是独立的 ι。'
        case='合写'
    else:
        text=''.join(map(letter,body))
        direct=''.join(map(word,body))
    if case=='混排':assert text==MIXED[q]
    if key==EXCEPTION:assert text=='δίφθογγος'
    if not context:context='例词或片段' if len(text)>1 else '单字对照'
    if text==direct:tag=''
    if case!='混排':assert (text==direct)==(tag==''),(key,text,ss)
    return script,case,context,text,tag+'=1' if tag else '',direct,note

def entries(p,db):
    records=[];parts=[];seen=Counter()
    for (d,n,q),run in collect(db):
        script,case,title,text,feat,direct,note=spelling(p,(d,n,q),run)
        rid=f'{DOCS[d]}-{n}-{q}'
        seq=packed(r['seq'] for r in run)
        ids=packed(r['sid'] for r in run)
        records.append(dict(id=rid,doc=d,page=n,seq=seq,ids=ids,script=script,case=case,
                         title=title,text=text,feature=feat,word=direct,note=note,run=run))
        for r in run:
            s=r['sid'];code=f"0x{r['code']:02X}"
            parts.append([rid,d,n,r['seq'],s,r['uid'],r['obj'],code,codes(r['raw']),u(r['cp']),
                          r['x'],r['y'],r['em'],'line-end' if (d,n,r['seq'])==(2,21,665) else 'ink'])
            if s in SELECTED:seen[s]+=1
    assert len({tuple(row[1:4]) for row in parts})==len(parts)
    assert seen==Counter({s:sum(r['count'] for r in p.by[s]) for s in SELECTED})
    assert sum(seen[s] for s in LETTERS)==318 and sum(seen[s] for s in DEMO)==98
    tsv('script-examples','example_id doc page paint_seq shape_ids script kind context text text_codes features word_text word_codes note proof',
         [[r['id'],r['doc'],r['page'],r['seq'],r['ids'],r['script'],r['case'],r['title'],r['text'],codes(r['text']),
           r['feature'],r['word'],codes(r['word']),r['note'],'work/scripts.html#'+r['id']] for r in records])
    tsv('script-parts','example_id doc page seq shape_id slot_id font_object byte extracted_as display_code x_pt y_pt em_pt role',parts)
    print('Examples',len(records),len(parts),Counter(r['script'] for r in records),Counter(r['case'] for r in records))
    return records


def originals(p,records):
    """Crop actual pages at 5x. Retain both halves of the one broken word."""
    bypage=defaultdict(list)
    for entry in records:bypage[entry['doc'],entry['page']].append(entry)
    k=5
    for (doc,n),rows in bypage.items():
        src=pdfium.PdfDocument(PDFS[doc]);pg=src[n-1]
        h=pg.get_height()
        bmp=pg.render(scale=k,grayscale=True)
        pixels=bmp.to_pil()
        for row in rows:
            strokes=row.pop('run')
            row['raw']=''.join(a['raw'] for a in strokes)
            row['source']=[[r['sid'],r['seq'],r['obj'],f"0x{r['code']:02X}",r['raw']] for r in strokes]
            groups=[strokes[:7],strokes[7:]] if row['case']=='跨行' else [strokes]
            row['clips']=[]
            for run in groups:
                pts=[(r['x']+v[-2]*r['em']/1000,h-r['y']-v[-1]*r['em']/1000)
                     for r in run for op,v in p.shapes[r['sid']]['ops']]
                xx,yy=zip(*pts)
                mid=(max(xx)+min(xx))/2
                cy=(max(yy)+min(yy))/2
                height=max(12,(max(yy)-min(yy))*.5+3.5,run[0]['em']*.9)
                width=max((max(xx)-min(xx))*.5+6,4.2*height)
                clip=pixels.crop(tuple(round(a*k) for a in (mid-width,cy-height,mid+width,cy+height)))
                buf=io.BytesIO()
                clip.save(buf,'PNG')
                assert clip.getextrema()[0]<100
                row['clips'].append([base64.b64encode(buf.getvalue()).decode('ascii'),
                                     round(25*(max(xx)-min(xx))/width,3)])
        pixels.close();bmp.close();pg.close();src.close()

def print_proof(p,db):
    assert sha(FONT.read_bytes())==read(WORK/'builds.json')[0]['sha256']
    scores=compare(p)
    form_index(p,scores)
    records=entries(p,db)
    assert len(records)==180 and sum(len(r['run']) for r in records)==445
    originals(p,records)
    data={'rows':records,'files':DOCS,'urls':['../../'+quote(path.relative_to(ROOT).as_posix()) for path in PDFS]}
    page=(OUT/'scripts.template.html').read_text(encoding='utf8')
    content=json.dumps(data,ensure_ascii=False,separators=(',',':')).replace('<','\\u003c')
    page=page.replace('@@DATA@@',content).replace('@@FONT@@',base64.b64encode(FONT.read_bytes()).decode('ascii'))
    (WORK/'scripts.html').write_text(page,encoding='utf8')
    return scores

if __name__=='__main__':
    with sqlite3.connect(WORK/'pages.sqlite') as db:
        db.row_factory=sqlite3.Row
        print_proof(Plan(),db)

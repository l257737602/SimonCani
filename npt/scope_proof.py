"""Proof for the complete 0.160 outside list and both §7.32 tables."""
import base64,io,json,sqlite3
from collections import Counter
from urllib.parse import quote
from PIL import Image,ImageDraw,ImageFont
import pypdfium2 as pdfium
from fontTools.ttLib import TTFont
from plan import OUT,WORK,ROOT,Plan,PDFS,pool,u,read,sha
from snippets import firsts
import print_map as pm
from catalog import tsv,packed
from scope_draw import LIGATURES
from contrast_draw import PAIRS,RIGHT,ALTERNATES
from scope_parts import EXAMPLES,SLICES,ORIGINAL_OUTSIDE,TABLE,ITALIC,CELLS,PUBLIC
from phone_proof import metrics
from romance import plates

FONT=OUT/'SimonCani-NPT.otf'
FILES=['FIRST','MAIN','22A','22B']
LETTERS={s:c for c,s in ITALIC.items()}
VOICE={717:'B',725:'C',726:'D',718:'E',719:'F',724:'F+',741:'G1',742:'G2',
       743:'G3',744:'G4',734:'H',735:'I',736:'J',737:'K'}
GREEK={3108,3109,3110,3121,3122,3123,3125,3126,3127,3134,3138}
# A shape can serve more than one purpose. These are routing decisions,
# not instructions to replace the extracted text in every occurrence.
SPECIAL={
    **{s:'§7.40 · 希腊字母辨形' for s in range(1397,1408)},
    **{s:'§7.40 · 西里尔字母辨形' for s in range(1408,1414)},
    1421:'§7.41 · 混用字母示例',1386:'例词中相向的尖号',
    2145:'祖鲁语例词中的连写',2146:'威尔士语例词中的大写连写',2147:'威尔士语例词中的小写连写',
    568:'角度说明中的菱形',684:'图内小型大写 L',1470:'图中的 D 形标记',1471:'图中的 J 形标记',
    705:'单位 cm 的连写',706:'单位 c/s 的连写',835:'图 7.1 的举例缩写',483:'例词之间的缩写',
    336:'作者署名的连写',328:'百分号位置',349:'例词中的短竖笔字形',348:'field 中与右侧字母配合的 f',
    **{s:'IPA 缩写中的专用字样' for s in (184,185,207,1039,1040,1041)},
}
TYPE_LIG={139,293,334,415,569,299,324,3154,3156,320,674,1501,2923,389,432,435,484,561,609}
PUNCT={148,260,291,433,434,1373,1375,1429}
GROUPS={'add':'0.170 补入','body':'正文字样','title':'标题与书名',
        'language':'文字例词','history':'字体示例','cover':'封面','ornament':'装饰'}



def classify(s,family):
    if s in SLICES:
        if s in SPECIAL:return 'add',SPECIAL[s]
        if s in TABLE:return 'add','§7.32 · 双向对照表'
        if s in LETTERS:return 'add','斜体小写字母'
        if s in CELLS:return 'add','图 4.4 · 发声图格 '+VOICE[s]
        if s in LIGATURES:return 'add','§7.39 · 连写反例'
        if s in PUBLIC:return 'add','重音或分音符字母'
        if s in GREEK:return 'add','第 22 章 · 希腊文附标'
        if 2821<=s<=2823:return 'add','豪萨语例词 · 钩形字母'
        if s in (1391,1392):return 'add','第 7 章 · 近形对照'
        if s in (801,803,649):return 'add','图 7.3 · 下表对照写法'
        if s in (986,987,988):return 'add','第 7 章 · 字母变体'
        return 'add','其他例词、对照及附标'
    if s in TYPE_LIG:return 'body','正文或标题的连写，保留分写字母'
    if s in PUNCT:return 'body','正文标点或 & 形，按原页核对'
    if family.startswith('Arial'):return 'cover','封面字样由封面样式处理'
    if family in ('ManojManoj','CarolCarol','ColtoColto','FridaFrida'):
        return 'history','字体比较中的同一组例字'
    if family.startswith(('Diana','Esopo')):return 'language','希腊文例词和附标'
    if family.startswith('Ciril'):return 'language','西里尔文例词'
    if s==1587:return 'ornament','花饰单独排版'
    if family.startswith(('Alibi','Adde','Anglo','Azzurro')):return 'title','由标题、书名或强调样式处理'
    assert family.startswith('Abile'),(s,family)
    return 'body','正文、数字及标点由正文样式处理'


def encoded(text):
    return packed(u(ord(c)) for c in text)


def as_image(image,fmt='PNG'):
    stream=io.BytesIO()
    image.save(stream,fmt,lossless=True)
    return base64.b64encode(stream.getvalue()).decode('ascii')


def crop(im,box,k):
    return im.crop(tuple(round(n*k) for n in box))


def context(im,r,height,k,p):
    x,y,em=r['x'],height-r['y'],r['em']
    pts=[v[-2] for _,v in p.shapes[r['sid']]['ops']]
    cx=x+(min(pts)+max(pts))*em/2000
    cy=y-em*.23
    h=em*1.06
    return as_image(crop(im,(cx-h*4,cy-h,cx+h*4,cy+h),k).resize((480,120),Image.Resampling.LANCZOS),'WEBP')


def proof_line(im,rows,height,k,p,fonts):
    """Compare pixels at the original point coordinates, without applying
    another round of kerning, normalization, ligatures or mark attachment."""
    em=rows[0]['em']
    baseline=height-rows[0]['y']
    assert all(r['em']==em and abs(height-r['y']-baseline)<.1 for r in rows)
    ys=[v[-1]*em/1000 for r in rows for _,v in p.shapes[r['sid']]['ops']]
    left=rows[0]['x']-3
    top=baseline-max(9.25,max(ys)+.65)
    bottom=baseline+max(3.8,.75-min(ys))
    # For a line continued without its left bracket, leave its first
    # column blank and avoid bringing the following column into the crop.
    if rows[0]['seq'] in (1723,1827):
        left=237.35
    width=135
    reference=crop(im,(left,top,left+width,bottom),k)
    sample=Image.new('L',reference.size,255)
    pen=ImageDraw.Draw(sample)
    for r in rows:
        size=round(k*r['em'])
        if size not in fonts:
            fonts[size]=ImageFont.truetype(str(FONT),size,layout_engine=ImageFont.Layout.BASIC)
        pen.text((round(k*r['x'])-round(k*left),round(k*(height-r['y']))-round(k*top)),
                 chr(r['cp']),font=fonts[size],fill=0,anchor='ls')
    assert sample.getextrema()[0]<96 and reference.getextrema()[0]<96,(
        rows[0]['seq'],sample.getextrema(),reference.getextrema())
    return as_image(reference),as_image(sample)


def table_views(entries,p):
    index={};views=[];fonts={};k=6
    doc=pdfium.PdfDocument(PDFS[1])
    for pg in (23,24):
        page=doc[pg-1]
        height=page.get_height()
        bm=page.render(scale=k,grayscale=True)
        im=bm.to_pil()
        for entry in (e for e in entries if e['pg']==pg):
            lines=[]
            for line in entry['lines']:
                rs=line['rows']
                images=proof_line(im,rs,height,k,p,fonts)
                for r in rs:
                    sid=r['sid']
                    if sid in TABLE and sid not in index:
                        index[sid]=(pg,r,context(im,r,height,k,p),entry['id'])
                marks=[[r['sid'],r['cp'],r['seq'],r['obj'],r['code'],r['side']] for r in rs]
                lines.append([line['col'],line['line'],*images,marks])
            views.append([entry['id'],pg,lines])
        im.close();bm.close();page.close()
    doc.close()
    assert index.keys()==TABLE
    return views,index


def example_view(db,p):
    marks=','.join('?' for _ in SPECIAL)
    data=[];where={}
    for r in db.execute(f"""select doc,page,seq,sid,uid,obj,code,raw,x,y,em,rotated
            from evidence where sid in ({marks}) order by doc,page,seq""",sorted(SPECIAL)):
        s=r['sid']
        assert p.rows[s]['cp'] is not None
        data.append([s,SPECIAL[s],u(p.rows[s]['cp']),r['doc'],r['page'],r['seq'],r['uid'],r['obj'],
                     f"0x{r['code']:02X}",encoded(r['raw']),r['x'],r['y'],r['em'],r['rotated']])
        where[r['doc'],r['page'],r['seq']]=s
    assert {r[0] for r in data}==SPECIAL.keys()==EXAMPLES and len(data)==257
    tsv('scope-examples','shape_id role display_code doc page seq slot_id font_object byte extracted_as x_pt y_pt em_pt rotated',data)
    # One and the same Greek type is compared with two distinct phones.
    compare=[];examples={}
    for i,(q1,s1,q2,s2) in enumerate(PAIRS,1):
        assert where[1,28,q2]==s2
        left=db.execute('select sid,cp from evidence where doc=1 and page=28 and seq=?',(q1,)).fetchone()
        assert left['sid']==s1 and left['cp']==p.rows[s1]['cp'] and left['cp'] is not None
        if i==14:
            examples14=db.execute('select raw,y from evidence where doc=1 and page=28 and seq in (439,441) order by seq').fetchall()
            assert [r['raw'] for r in examples14]==['k','k'] and examples14[0]['y']>examples14[1]['y']+14
        refs=[r[0] for r in db.execute('select reading_id from reading_parts where doc=1 and page=28 and seq in (?,?) order by seq',(q1,q2))]
        assert len(refs)==2 and refs[1]==refs[0]+1
        compare.append([i,1,28,108,q1,s1,u(left['cp']),q2,s2,'Greek' if i<=12 else 'Cyrillic',
                        RIGHT[s2],u(ord(RIGHT[s2])),'ss05=1' if s2 in ALTERNATES else '',
                        u(p.rows[s2]['cp']),*refs])
        examples.setdefault(s2,[]).append([s1,left['cp'],q1,q2])
    tsv('contrasts-740','pair_id doc page printed_page phonetic_seq phonetic_id phonetic_display_code example_seq example_id script letter input_code feature display_code left_reading right_reading',compare)
    print('Examples',len(SPECIAL),'forms in',len(data),'locations, §7.40',len(compare),'pairs')
    return examples


def outside(p,db,index,scores):
    crops=read(WORK/'snippets.json')
    first=firsts()
    pairs=example_view(db,p)
    data=[];cards=[];totals=Counter()
    assert len(ORIGINAL_OUTSIDE)==799 and len(SLICES)==365
    assert ORIGINAL_OUTSIDE-SLICES.keys()==pm.TEXT.keys()
    assert set(pm.COVER)=={r['id'] for r in p.rows if r['status']=='outside'}
    assert set(LETTERS)-TABLE=={98,304} and len(TABLE)==258
    for s in sorted(ORIGINAL_OUTSIDE):
        freq=Counter()
        for r in p.by[s]:freq[pool(r)]+=r['count']
        dominant=max(sorted(freq),key=freq.get)
        action,role=classify(s,dominant)
        if s in index:
            page,paint,clip,entry=index[s]
            slot=p.src[paint['uid']]
            doc=1;seq=paint['seq']
        else:
            slot=next(v for v in p.by[s] if pool(v)==dominant)
            doc,page,seq,uid,*_=first[slot['uid']]
            clip=crops[uid];entry=''
        assert slot['sid']==s and slot['doc']==doc and clip
        row=p.rows[s];cp=row['cp'];src=row['source']
        count=sum(freq.values())
        totals[action]+=1
        slots=len(p.by[s]);raw=slot['raw']
        score=f'{scores[s]:.5f}' if s in scores else ''
        code=f"0x{slot['code']:02X}"
        letter=LETTERS.get(s,RIGHT.get(s,''))
        feature='ss04' if s in LETTERS else 'ss05' if s in ALTERNATES else ''
        if s in pm.TEXT:
            letter=pm.TEXT[s]
            feature=pm.tag_for(s)
            if s in pm.ALL:
                role=pm.ROLE[s]+' · '+('原形码' if not feature and s not in pm.PUBLIC else '连写' if len(letter)>1 else '字母或标点')
                if s==1587:role='装饰花饰，仅按图形保存'
                if s in range(2138,2145):role='§9.27 · 原页存疑，参看例词校样'
            else:role='封面 · 按 Arial 文字样式处理'
        data.append([s,action,role,u(cp),src,p.shapes[s]['width'],score,count,slots,doc,page,seq,
                     slot['uid'],slot['obj'],slot['font'],code,encoded(raw),letter,
                     feature+'=1' if feature else '',entry])
        cards.append(dict(id=s,action=action,role=role,cp=cp,src=src,score=score,n=count,slots=slots,
                          doc=doc,page=page,seq=seq,obj=slot['obj'],font=pool(slot),byte=code,raw=raw,
                          ch=letter,feat=feature,example=s in EXAMPLES,entry=entry,clip=clip,pairs=pairs.get(s,[])))
    assert sum(c['n'] for c in cards)==243604 and sum(c['slots'] for c in cards)==3394
    assert sum(c['n'] for c in cards if c['cp'])==243400
    assert sum(totals.values())==799 and totals['add']==365
    tsv('scope','shape_id decision role shape_code source width dice_500 occurrences slots doc page seq slot_id font_object subset byte extracted_as input_letter feature table_entry',data)
    print('Scope',dict(totals))
    return cards


def html(name,rows):
    source=(OUT/'scope.template.html').read_text('utf8')
    title='§7.32　罗曼语记音对照' if name=='romance' else '全书 799 种印形核查'
    data=dict(mode=name,rows=rows,groups=GROUPS,files=FILES,
              urls=['../../'+quote(path.relative_to(ROOT).as_posix()) for path in PDFS])
    payload=json.dumps(data,ensure_ascii=False,separators=(',',':')).replace('<','\\u003c')
    page=source.replace('@@TITLE@@',title).replace('@@DATA@@',payload)
    page=page.replace('@@FONT@@',base64.b64encode(FONT.read_bytes()).decode('ascii'))
    (WORK/(name+'.html')).write_text(page,encoding='utf8')


def scope_proof(p):
    assert sha(FONT.read_bytes())==read(WORK/'builds.json')[0]['sha256']
    font=TTFont(FONT)
    scores=metrics(p,sorted(SLICES),minimum=.94)
    revised=metrics(p,[815,816,817,819],minimum=.98)
    print('Scope Dice',min(scores.values()),sum(scores.values())/len(scores),'accents',revised)
    with sqlite3.connect(WORK/'pages.sqlite') as db:
        db.row_factory=sqlite3.Row
        entries=plates(db,p,font.getBestCmap())
        table,index=table_views(entries,p)
        from print_proof import print_proof
        scores.update(print_proof(p,db))
        cards=outside(p,db,index,scores)
    html('scope',cards)
    html('romance',table)
    from scope_sheet import sheet,contrast_sheet
    sheet(p,cards,table,VOICE)
    contrast_sheet(p)
    font.close()


if __name__=='__main__':
    scope_proof(Plan())

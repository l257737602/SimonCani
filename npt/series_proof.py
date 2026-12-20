"""Proof the additional consonants against the page, with a paired index."""
import csv
from html import escape
from PIL import Image, ImageFont
from plan import OUT, WORK, u
from phone_proof import metrics
from series_draw import WIDTHS as SERIES_WIDTHS
from appendix_draw import WIDTHS as APPENDIX_WIDTHS
from sign_draw import WIDTHS as SIGN_WIDTHS
WIDTHS = SERIES_WIDTHS | APPENDIX_WIDTHS | SIGN_WIDTHS
from stop_index import data_uri, save_index
from stop_proof import sheet, INK, GREEN, GREY, RUST

# Page coordinates in points, from the top left. The x coordinate identifies
# a grid column and the y coordinate identifies the first row of each panel.
GRID = {
    '10.5.1':(65,177.5), '10.5.3':(66,106.5), '10.5.4':(77,552.5),
    '10.5.5':(67,350), '10.6.1':(66,263.5), '10.6.2':(79,287.5),
    '10.6.3':(66,636), '10.6.4':(79,257), '10.6.6':(68,588.5),
    '10.6.7':(77,410), '10.7.1':(66,410.5), '10.7.2':(79,105.5),
    '10.7.3':(79,411), '10.7.4':(76,681), '10.7.5':(65,190),
    '10.7.6':(65,360), '10.8.1':(79,423), '10.8.2':(68,562.5),
    '10.8.3':(77,248.5), '10.8.4':(79,511.5), '10.8.5':(70,174),
    '10.8.6':(274,478.5),
}
LARYNX = [(106,105,268,150),(286,105,502,150),(106,150,453,195),
          (106,200,268,245),(286,200,502,245),(106,245,453,290)]

def panel(row, glyphs):
    ref = row['section']
    if ref == '10.5.2':
        return LARYNX[int(row['position'])-1]
    if ref == '10.6.5.2':
        return (452,177,516,229)
    if ref == '10.6.5.1':
        n = int(row['figure_no'])
        if n < 89:
            x = 109 + (n-87)*230
            return x,504,x+154,554
        # Two adjacent transcriptions share each oral diagram.
        y = 593 + ((n-89)//2)*45.8
        return 338,y,477,y+45
    left, top = GRID[ref]
    g = glyphs[0]
    col = round((g['x']-left-10)/116.4)
    assert 0 <= col < 4
    left += col*116.4
    top += 44.55*round((842-g['y']-top-37)/44.55)
    return min(left,g['x']-3),top-1.6,left+111,max(top+43,842-g['y']+4)

def capture(pics, items, by, pg, image, scale):
    for row in items:
        for field in ('list','figure'):
            if int(row[field+'_page']) != pg:
                continue
            seq = row[field+'_seq']
            if field == 'list':
                seq += ' '+row['extra_seq'].replace('|',' ')
            section = row['section']
            group = [by[pg,int(q)] for q in seq.split()]
            if field == 'figure':
                box = panel(row,group)
            else:
                x = min(g['x'] for g in group)
                x2 = max(g['x'] for g in group)
                y = 842-group[0]['y']
                # Preserve the empty slash and the left bracket even for
                # an unpaired voiced symbol. Exclude the English gloss.
                left = 68 if pg%2 else 81
                end = left+58
                if row['extra_seq']:
                    end = max(end,x2+13 if section!='10.5.1' or row['list_no']!='18' else x2+14)
                if section == '10.8.6':
                    left,end = x-7,x+11
                box = left,y-10.5,end,y+4.1
            for g in group:
                assert box[0] < g['x'] < box[2] and box[1] < 842-g['y'] < box[3], (row,box,dict(g))
            pics[section,row['position'],field] = data_uri(image,box,scale)

def paired_index(items, pics, by, p):
    assert len(pics) == 702
    cards, links = [], []
    for row in items:
        ref, pos = row['section'],row['position']
        lp, fp = int(row['list_page']),int(row['figure_page'])
        n, m = row['list_no'] or '无编号', row['figure_no'] or '共用图'
        if pos == '1':
            links.append(f'<option value="{ref}">§{ref}　{escape(row["label"].split(" · ")[-1])}</option>')
        def link(pg, seq):
            return 'reading.html#r'+str(by[pg,int(seq.split()[0])]['reading_id'])
        def block(pg,seq,ids,tag):
            sids = list(map(int,ids.split()))
            cps = [p.rows[s]['cp'] for s in sids]
            shapes = ' '.join('#'+str(s) for s in sids)
            # The only four-part alternate is a pair of two-letter groups.
            chars = ' '.join(chr(cp) for cp in cps)
            if len(cps) == 4:
                chars = ''.join(map(chr,cps[:2]))+' '+''.join(map(chr,cps[2:]))
            codes = ' '.join(u(cp) for cp in cps)
            css = 'sample wide' if len(cps)>2 else 'sample'
            return (f'<div class="{css}"><a href="{link(pg,seq)}">{escape(tag)}</a>'
                    f'<div class="font">{escape(chars)}</div><code>{shapes}<br>{codes}</code></div>')
        main = block(lp,row['list_seq'],row['list_sid'],'主符号')
        if row['extra_seq']:
            for tag,seq,ids in zip(*(row[k].split(' | ') for k in ('extra_role','extra_seq','extra_sid')),strict=True):
                main += block(lp,seq,ids,tag)
        label = f'配图 {m}　·　PDF {fp}'
        other = ''
        if row['figure_seq']:
            label = f'<a href="{link(fp,row["figure_seq"])}">{label}</a>'
            other = block(fp,row['figure_seq'],row['figure_sid'],'图中')
        status = row['figure_matches']
        flag = {'主符号':'主符号相同','另写':'与另写相同','简记':'与简记相同','待核':'待复核','共用图':'共用图'}[status]
        cards.append(f'''<article id="d{ref}-{pos}" data-sec="{ref}" data-status="{status}">
<div class="place"><small>§{ref}　/　第 {pos} 项</small><h2>{escape(row['label'])}</h2>
<b>{flag}</b><p>{escape(row['note'])}</p></div>
<div><a href="{link(lp,row['list_seq'])}">正文 {n}　·　PDF {lp}</a>
<img class="list" alt="正文 {n}" src="data:image/png;base64,{pics[ref,pos,'list']}">{main}</div>
<div>{label}<img alt="配图 {m}" src="data:image/png;base64,{pics[ref,pos,'figure']}">{other}</div>
</article>''')
    header = '''<header><small>SIMONCANI NPT　/　0.180　　 <a href="reading.html">逐处核对</a>　　
<a href="series-1.png">补字校样 1</a>　 <a href="series-2.png">补字校样 2</a>　 <a href="series-3.png">附录补字</a>　 <a href="series-4.png">标题及附标</a>　 <a href="details.png">11 组待核</a></small>
<h1>擦音、近音、颤音与边音的 351 项图文对照</h1>
<p>§10.5–8 按小节和位置配对，保留各自的印刷编号。327 项主符号相同，6 项与另写相同，2 项与简记相同，5 项共用一幅无编号图，11 项待复核。</p>
<p>黑色为 PDF 原页局部。绿色用主测试版重排，字形号和私用区码位只适用于本项目。点击符号旁的标签可查原页位置。部分喉部图共用一个口腔图，须核对图中编号。</p></header>'''
    extra = '<option value="简记">与简记相同</option><option value="共用图">共用图</option>'
    save_index('details','辅音详表图文对照',header,links,cards,extra)

def series_proof(doc, p, parts):
    with (OUT/'details.tsv').open(encoding='utf-8-sig') as f:
        items = list(csv.DictReader(f,delimiter='\t'))
    diffs = [r for r in items if r['figure_matches']=='待核']
    assert len(diffs)==11 and all(r['all_in_NPT']=='1' for r in items)
    groups = [sorted(SERIES_WIDTHS)[:70], sorted(SERIES_WIDTHS)[70:], sorted(APPENDIX_WIDTHS), sorted(SIGN_WIDTHS)]
    ids = [s for group in groups for s in group]
    places = {s:(i,j) for i,group in enumerate(groups) for j,s in enumerate(group)}
    by = {(r['page'],r['seq']):r for group in parts.values() for r in group if 91<=r['page']<=145}
    target = {}
    for (pg,q),r in sorted(by.items(),key=lambda a:(a[0][0]<112,a[0])):
        if r['sid'] in SIGN_WIDTHS:
            if r['sid'] not in target or pg<target[r['sid']]['page']:
                target[r['sid']]=r
        elif r['sid'] in (APPENDIX_WIDTHS if pg>=132 else SERIES_WIDTHS):
            target.setdefault(r['sid'],r)
    assert len(target)==len(ids)==186
    assert sum(112<=target[s]['page']<=131 for s in SERIES_WIDTHS)==110
    scores = metrics(p,ids,minimum=.96)
    with (OUT/'series-forms.tsv').open('w',encoding='utf-8-sig',newline='') as f:
        w = csv.writer(f,delimiter='\t',lineterminator='\n')
        w.writerow('shape_id shape_code source page seq width dice_500'.split())
        for s in ids:
            row, r = p.rows[s],target[s]
            w.writerow([s,u(row['cp']),row['source'],r['page'],r['seq'],WIDTHS[s],f'{scores[s]:.5f}'])
    print('Series additions',len(ids),'minimum silhouette score',min(scores,key=scores.get),round(min(scores.values()),5))
    sheets = []
    for page, group in enumerate(groups,1):
        out,pen,label = sheet(1540,245+151*((len(group)+6)//7))
        label(37,51,'辅音补字    /    ' + f'#{group[0]} – #{group[-1]}',34,INK,True)
        label(1190,51,f'SimonCani   0.180      {page} / 4',23,GREEN,True)
        label(37,110,'左为原书局部，右为主测试版。下方标出 PDF 页序、绘制序号和项目码位。',21,GREY)
        label(1090,110,'橙点标出需细看轮廓的字形。',20,RUST)
        label(37,out.height-46,'共 186 个新增字形。印刷编号、原图及异文可在 details.html 和 reading.html 中逐处对照。',19,GREY)
        sheets.append((out,pen,label))
    comp,line,text = sheet(1410,1570)
    text(37,52,'正文与配图    /    11 组待核',34,INK,True)
    text(1088,54,'§10.5 – §10.8    /    351 项',21,GREEN,True)
    text(37,110,'两栏均取自原页。编号沿用原书。符号不同也可能是有意采用了另一种写法，暂不改动。',21,GREY)
    text(54,171,'小节与部位',19,GREY,True)
    text(466,171,'正文列表',19,GREEN,True)
    text(927,171,'发音器官图',19,RUST,True)
    for i,row in enumerate(diffs):
        y = 197+i*112
        line.rectangle((36,y,1374,y+104),fill='white')
        text(53,y+29,'§'+row['section']+'    /    第 '+row['position']+' 项',18,GREY)
        text(53,y+69,row['label'].split(' · ')[0],19,INK,True)
        for x in (444,900):
            line.line((x,y+16,x,y+88),fill='#cfddd6')
    text(37,1472,'§10.5.2 的图 45 和 46 都印了 #2504，但喉部状态不同。正文中第二个符号是 #2505。',20,INK,True)
    text(37,1521,'§10.6.5.1 的两组轮廓差异很小。§10.6.7 的 106 与 107 在两处顺序相反。',19,GREY)
    pics = {}
    k,size = 8,68
    npt = ImageFont.truetype(str(OUT/'SimonCani-NPT.otf'),size)
    for pg in sorted({r['page'] for r in target.values()}|set(range(112,132))):
        page=doc[pg-1]
        bmp=page.render(scale=k,grayscale=True)
        im=bmp.to_pil()
        height=page.get_height()
        capture(pics,items,by,pg,im,k)
        def paste(out,x,baseline,r):
            xx,yy=zip(*(v[-2:] for _,v in p.shapes[r['sid']]['ops']))
            l,h=(min(xx)-14)/1000,(max(xx)+14)/1000
            a,b=(min(yy)-16)/1000,(max(yy)+16)/1000
            y=height-r['y']
            em=r['em']
            crop=im.crop(tuple(round(t*k) for t in (r['x']+em*l,y-em*b,r['x']+em*h,y-em*a)))
            crop=crop.resize((round((h-l)*size),round((b-a)*size)),Image.Resampling.LANCZOS)
            out.paste(crop,(x-crop.width//2,baseline-round(size*b)))
        for i,s in enumerate(ids):
            r=target[s]
            if r['page']!=pg:
                continue
            index,j=places[s]
            out,pen,label=sheets[index]
            x=36+(j%7)*211
            y=158+(j//7)*151
            pen.rectangle((x,y,x+202,y+142),fill='white')
            label(x+13,y+16,'#'+str(s),16,GREY,True)
            if scores[s]<.98 or s in (2155,2557):
                pen.ellipse((x+175,y+14,x+184,y+23),fill=RUST)
            label(x+13,y+126,f"{pg} / {r['seq']}",15,GREY)
            label(x+117,y+126,u(p.rows[s]['cp']),15,GREEN)
            pen.line((x+101,y+26,x+101,y+104),fill='#cfddd6')
            paste(out,x+52,y+88,r)
            pen.text((x+153,y+88),chr(p.rows[s]['cp']),font=npt,fill=GREEN,anchor='ms')
        for i,row in enumerate(diffs):
            y=197+i*112
            for field,x,color in [('list',461,GREEN),('figure',920,RUST)]:
                if int(row[field+'_page'])!=pg:
                    continue
                qs=row[field+'_seq'].split()
                ss=row[field+'_sid'].split()
                for j,(q,s) in enumerate(zip(qs,ss,strict=True)):
                    r=by[pg,int(q)]
                    assert r['sid']==int(s)
                    paste(comp,x+37+j*76,y+68,r)
                text(x+164,y+30,row[field+'_no']+'   /   #'+'   #'.join(ss),19,color,True)
                text(x+164,y+71,f"PDF {pg}    序号 "+'、'.join(qs),17,GREY)
        bmp.close()
        page.close()
    for i,(out,_,_) in enumerate(sheets,1):
        out.save(WORK/f'series-{i}.png')
    comp.save(WORK/'details.png')
    paired_index(items,pics,by,p)

if __name__=='__main__':
    import sqlite3
    from collections import defaultdict
    import pypdfium2 as pdfium
    from plan import Plan, PDFS
    parts=defaultdict(list)
    with sqlite3.connect(WORK/'pages.sqlite') as db:
        db.row_factory=sqlite3.Row
        for r in db.execute('select * from reading_parts join evidence using(doc,page,seq,sid)'):
            parts[r['reading_id']].append(r)
    with pdfium.PdfDocument(PDFS[1]) as doc:
        series_proof(doc,Plan(),parts)

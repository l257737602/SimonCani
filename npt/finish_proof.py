"""Visual comparison and occurrence export for the 93 forms completed in 0.160."""
import base64
import csv
import sqlite3
from collections import Counter,defaultdict
from html import escape
from urllib.parse import quote

import pypdfium2 as pdfium
from PIL import Image,ImageFont
from finish_draw import WIDTHS,origin
from finished import EXTRA,EXTERNAL
from phone_proof import metrics
from plan import ROOT,OUT,WORK,PDFS,Plan,u,chapter
from stop_proof import sheet,INK,GREEN,GREY

BOOK=('FIRST','MAIN','22A','22B')
VOWELS=sorted(s for s in WIDTHS if 1533<=s<=1621)
OTHERS=sorted(WIDTHS.keys()-set(VOWELS))
assert (len(VOWELS),len(OTHERS))==(48,45)


def records(p):
    with sqlite3.connect(WORK/'pages.sqlite') as db:
        db.row_factory=sqlite3.Row
        rows=[dict(r) for r in db.execute('''
            select e.*,r.id as rid,r.reference,r.label,r.input_codes
            from evidence e
            left join reading_parts rp using(doc,page,seq,sid)
            left join readings r on r.id=rp.reading_id
            where e.source in ('001-finish','002-finish','finish-drawn')
            order by e.sid,e.doc,e.page,e.seq''')]
    external={(d,pg,q,s) for (d,pg),items in EXTRA.items() for q,s in items}
    assert external=={(r['doc'],r['page'],r['seq'],r['sid']) for r in rows if r['doc']!=1}
    assert len(rows)==171 and len({(r['doc'],r['page'],r['seq']) for r in rows})==171
    assert {r['sid'] for r in rows}==set(WIDTHS)
    assert Counter(r['doc'] for r in rows)=={0:13,1:154,2:3,3:1}
    for r in rows:
        s=r['sid']
        assert not r['rotated'] and r['source']==origin(s)
        assert r['cp']==0xf0000+s and p.shapes[s]['width']==WIDTHS[s]
        if r['doc']==1:
            assert r['rid'] and r['input_codes']==u(r['cp'])
        else:
            assert not r['rid']
            r['label']=EXTERNAL[s]
            r['reference']=BOOK[r['doc']]
        r['byte']=f"0x{r['code']:02X}"
        r['extracted_as']=' '.join(u(ord(c)) for c in r['raw'])
    assert {(r['doc'],r['obj'],r['sid']) for r in rows if r['raw']=='í'}=={
        (0,956,821),(1,105,1150),(1,435,1588)}
    return rows


def exports(rows,scores):
    count=Counter(r['sid'] for r in rows)
    samples={}
    for r in rows:
        s=r['sid']
        # Prefer the chart to a running-text example of the same glyph.
        # The preceding line reaches into the accent area on p.21.
        if s==1154 and r['page']!=24:
            continue
        if s not in samples or (r['reference'] in ('8.12','8.14','8.18','8.19')
                                and samples[s]['reference']!=r['reference']):
            samples[s]=r
    common='doc chapter page seq slot_id subset object byte extracted_as reading_id reference label'.split()
    def info(r):
        return [r['doc'],chapter(r['doc'],r['page']),r['page'],r['seq'],r['uid'],r['subset'],
                r['obj'],r['byte'],r['extracted_as'],r['rid'] or '',r['reference'],r['label']]
    with (OUT/'finished-forms.tsv').open('w',encoding='utf-8-sig',newline='') as fp:
        w=csv.writer(fp,delimiter='\t',lineterminator='\n')
        w.writerow('shape_id shape_code source width dice_500 occurrences'.split()+common)
        for s,r in samples.items():
            w.writerow([s,u(r['cp']),r['source'],WIDTHS[s],f'{scores[s]:.5f}',count[s]]+info(r))
    with (OUT/'finished-occurrences.tsv').open('w',encoding='utf-8-sig',newline='') as fp:
        w=csv.writer(fp,delimiter='\t',lineterminator='\n')
        w.writerow('shape_id shape_code source'.split()+common+['x_pt','y_pt','em_pt'])
        for r in rows:
            w.writerow([r['sid'],u(r['cp']),r['source']]+info(r)+[r['x'],r['y'],r['em']])
    return samples


def board(title,caption,ids,samples,clips,filename):
    out,pen,txt=sheet(1512,1478)
    txt(36,52,title,35,INK,True)
    txt(1225,54,'SimonCani  0.180',23,GREEN,True)
    txt(38,110,'每格左侧为原页局部，右侧为新字体实排。下方依次标出文件、PDF 页序和绘制序号。',22,GREY)
    for i,s in enumerate(ids):
        r=samples[s]
        x,y=36+i%6*241,153+i//6*154
        pen.rectangle((x,y,x+230,y+144),fill='white')
        txt(x+12,y+21,'#'+str(s),18,INK,True)
        txt(x+126,y+21,u(r['cp']),17,GREEN)
        pen.line((x+115,y+44,x+115,y+109),fill='#d3dfd8')
        # Both images use the same em, baseline and visible ink center.
        im,size,middle,high,low=clips[s]
        baseline=y+76+round((high+low)*size/2000)
        out.paste(im,(x+58-im.width//2,baseline-round(high*size/1000)))
        font=ImageFont.truetype(str(OUT/'SimonCani-NPT.otf'),size)
        pen.text((x+173-round(middle*size/1000),baseline),chr(r['cp']),anchor='ls',
                 font=font,fill=GREEN)
        txt(x+12,y+126,f"{BOOK[r['doc']]}   {r['page']}  /  {r['seq']}",16,GREY)
    txt(38,1429,caption,20,GREY)
    out.save(WORK/filename)


def crop(r,p,pix,k,h):
    xs,ys=zip(*(v[-2:] for _,v in p.shapes[r['sid']]['ops']))
    left,right=min(xs)-16,max(xs)+16
    high,low=max(ys)+23,min(ys)-23
    em=r['em']/1000
    x,y=r['x'],h-r['y']
    box=x+left*em,y-high*em,x+right*em,y-low*em
    # For the two overhangs the neighbouring letter enters the rectangular
    # crop. Split in the clear gap between the base and its detached mark,
    # retaining the original pixels in each source window.
    bounds=tuple(round(v*k) for v in box)
    if r['sid'] in (3151,442):
        gap=423 if r['sid']==3151 else -53
        l,t,b,bot=bounds
        split=round(k*(y-gap*em))
        upper_l=round(k*(x+18*em)) if r['sid']==442 else l
        lower_r=round(k*(x+258*em)) if r['sid']==3151 else b
        clip=Image.new('L',(b-l,bot-t),255)
        clip.paste(pix.crop((upper_l,t,b,split)),(upper_l-l,0))
        clip.paste(pix.crop((l,split,lower_r,bot)),(0,split-t))
    else:
        clip=pix.crop(bounds)
    size=min(88,round(77000/(high-low)))
    clip=clip.resize((round((right-left)*size/1000),round((high-low)*size/1000)),Image.Resampling.LANCZOS)
    return clip,size,(left+right)/2,high,low


def card(r,pic):
    s,d,pg,q=r['sid'],r['doc'],r['page'],r['seq']
    url='../../'+quote(PDFS[d].relative_to(ROOT).as_posix())+'#page='+str(pg)
    ref=escape(r['reference'])
    if r['rid']:
        ref=f'<a href="reading.html#r{r["rid"]}">{ref}</a>'
    return f'''<article id="p{d}-{pg}-{q}" data-sid="{s}" data-doc="{d}" data-raw="{escape(r['raw'])}">
<div class="address"><span class="ink">{chr(r['cp'])}</span><div><b>#{s}</b><br><code>{u(r['cp'])}</code></div></div>
<div class="photo"><img alt="{BOOK[d]} 第 {pg} 页绘制序号 {q}" width="400" height="80" loading="lazy" src="data:image/png;base64,{pic}"></div>
<div><b>{escape(r['label'])}</b><div>{ref}　<a href="{url}">{BOOK[d]} {pg} / {q}</a></div>
<small>对象 {r['obj']}　{r['byte']}　提取为 <strong>{escape(r['raw'])}</strong>　{r['extracted_as']}</small>
<div class="subset">{escape(r['subset'])}</div></div></article>'''


def finish_proof(p):
    from reading_proof import picture
    rows=records(p)
    scores=metrics(p,sorted(WIDTHS),minimum=.95)
    samples=exports(rows,scores)
    pages=defaultdict(list)
    for r in rows:
        pages[r['doc'],r['page']].append(r)
    clips={}
    for d,path in enumerate(PDFS):
        doc=pdfium.PdfDocument(path)
        for (book,pg),items in sorted(pages.items()):
            if d!=book:
                continue
            pdf=doc[pg-1]
            h=pdf.get_height()
            k=8
            bm=pdf.render(scale=k,grayscale=True)
            pix=bm.to_pil()
            for r in items:
                s=r['sid']
                if samples[s] is r:
                    clips[s]=crop(r,p,pix,k,h)
                r['card']=card(r,picture(p,[r],pix,k,h))
            bm.close()
            pdf.close()
        doc.close()
    board('第 8 章的过渡元音、唇形与音色    /    48 形',
          '图 8.12 与图 8.15 中排的过渡符号有 28 种在本版补入。#1543 与 #1549 的斜线方向相反。',
          VOWELS,samples,clips,'finish-vowels.png')
    board('附标、字母、图例与数字    /    45 形',
          'FIRST 为第 0–6 章，MAIN 为第 7–14 章，22A 和 22B 为第 22 章的两份文件。每个字形选取一处原页。',
          OTHERS,samples,clips,'finish-other.png')
    template=(OUT/'finished.template.html').read_text('utf8')
    font=base64.b64encode((OUT/'SimonCani-NPT.otf').read_bytes()).decode('ascii')
    html=template.replace('@@FONT@@',font).replace('@@CARDS@@','\n'.join(r['card'] for r in rows))
    (WORK/'finished.html').write_text(html,encoding='utf8')
    print('Finished:',len(samples),'forms',len(rows),'paints. Min/mean Dice',
          round(min(scores.values()),5),round(sum(scores.values())/len(scores),5))


if __name__=='__main__':
    finish_proof(Plan())

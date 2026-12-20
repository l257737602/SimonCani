"""Confirm the printed chapter ligature and adjacent numbers by paint order.

The digits below are transcriptions of the reference, not a claim about
which book the reference points to. Some of the references are external.
"""
import base64
import csv
from html import escape
from itertools import groupby
from urllib.parse import quote
import sqlite3
import pypdfium2 as pdfium
from PIL import ImageDraw
from plan import ROOT,OUT,WORK,PDFS,u,Plan

# Entries align with sorted paint positions. #148 in these two locations is
# printed as an ampersand, even though the extractor yields a quotation mark.
PRINTED={
    0:['4','2-3 & 5','2','15-21','15-23','23','22','16-21','7','2','5',
       '16-23','2-13','16-21','5','7-10','7','16-23','2','8-9','7','8','10-11',
       '8-10','8','2','2-13','16-23','16-23','2','5','2','3','5','9-10','2',
       '8-10','16-23','2','4-5','11'],
    1:['9-10','8','14','9-10','10','8','8','16-23','16-21','8-23','19','10',
       '11','16-23','2 & 4','16','15-23','2','14','5','17','10','6','10','10',
       '10','6','18','4','12-14','2','3','6','13','16-23','13','16-23','13','3',
       '6','12','14','4','11-12','17-22','13'],
    2:['16-21','16–21','15'],
}
FORMS=dict(zip('0123456789',[173,122,129,161,163,164,138,157,165,168]))
FORMS.update({'-':166,'–':244,' ':91,'&':148})
NAMES=('FIRST','MAIN','22A')
NEXT_PAGE={(1,181,3287):(182,20)}


def verify(p):
    with sqlite3.connect(WORK/'pages.sqlite') as db:
        db.row_factory=sqlite3.Row
        hits=[dict(r) for r in db.execute('''
            select e.*,r.id as rid,r.input_codes,r.features from evidence e
            left join reading_parts rp using(doc,page,seq,sid)
            left join readings r on rp.reading_id=r.id
            where e.sid=333 order by e.doc,e.page,e.seq''')]
        assert len(hits)==90 and len({(r['doc'],r['obj']) for r in hits})==15
        assert len({(r['doc'],r['page']) for r in hits})==59
        assert p.rows[333]['text']=='Ch' and p.rows[333]['cp']==0xf014d
        for d,group in groupby(hits,lambda r:r['doc']):
            for r,number in zip(group,PRINTED[d],strict=True):
                pg,q=r['page'],r['seq']
                assert not r['rotated'] and r['code']==0xe9 and r['raw']=='é'
                if d==1:
                    assert r['rid'] and r['input_codes']=='U+0043 U+0068' and r['features']=='dlig=1'
                n,start=NEXT_PAGE.get((d,pg,q),(pg,q+1))
                digits=[dict(t) for t in db.execute('''
                    select seq,sid,x,y,em from evidence where doc=? and page=?
                    and seq>=? and seq<? order by seq''',(d,n,start,start+len(number)))]
                assert [a['sid'] for a in digits]==[FORMS[c] for c in number],(d,pg,q,number)
                follow=db.execute('select sid from evidence where doc=? and page=? and seq=?',
                                  (d,n,start+len(number))).fetchone()
                assert follow is None or follow[0] not in [FORMS[c] for c in '0123456789-–']
                segments=[[r]]
                for t in digits:
                    if abs(t['y']-segments[-1][-1]['y'])>3:
                        segments.append([])
                    segments[-1].append(t)
                r.update(number=number,n=n,digits=digits,segments=segments,
                         mode='跨页' if n!=pg else '换行' if len(segments)>1 else '同行')
    assert sum(r['mode']=='换行' for r in hits)==6
    assert sum(r['mode']=='跨页' for r in hits)==1
    return hits


def crop(p,pix,h,k,group,first):
    x=group[0]['x']
    last=group[-1]
    end=last['x']+p.shapes[last['sid']]['width']*last['em']/1000
    y=h-group[0]['y']
    l=x-(40 if first else 8)
    bounds=l,y-13.7,min(pix.width/k,end+34),y+6.3
    im=pix.crop(tuple(round(v*k) for v in bounds)).convert('RGB')
    pen=ImageDraw.Draw(im)
    mid=round((x-l+(5 if first else 2))*k)
    pen.polygon([(mid-7,0),(mid+7,0),(mid,10)],fill='#b24623')
    # Only page pixels are shown. Subsequent lines have their own crop.
    return im


def proof(p):
    hits=verify(p)
    with (OUT/'chapter-refs.tsv').open('w',encoding='utf-8-sig',newline='') as fp:
        w=csv.writer(fp,delimiter='\t',lineterminator='\n')
        w.writerow('doc page seq subset object byte extracted_as shape_id shape_code input_codes features printed_reference flow number_page number_seqs number_shapes reading_id'.split())
        for r in hits:
            def series(k):
                return ' '.join(str(t[k]) for t in r['digits'])
            w.writerow([r['doc'],r['page'],r['seq'],r['subset'],r['obj'],f"0x{r['code']:02X}",
                        u(ord(r['raw'])),333,u(r['cp']),'U+0043 U+0068','dlig=1','Ch '+r['number'],
                        r['mode'],r['n'],series('seq'),series('sid'),r['rid'] or ''])
    import io
    cards=[]
    for d,subset in groupby(hits,lambda r:r['doc']):
        doc=pdfium.PdfDocument(PDFS[d])
        url='../../'+quote(PDFS[d].relative_to(ROOT).as_posix())
        for pg,group in groupby(subset,lambda r:r['page']):
            page=doc[pg-1]
            k=4
            bmp=page.render(scale=k,grayscale=True)
            pix=bmp.to_pil()
            for r in group:
                parts=[]
                for j,segment in enumerate(r['segments']):
                    if j and r['n']!=pg:
                        continuation=doc[r['n']-1]
                        bm=continuation.render(scale=k,grayscale=True)
                        im=crop(p,bm.to_pil(),continuation.get_height(),k,segment,False)
                        bm.close()
                        continuation.close()
                    else:
                        im=crop(p,pix,page.get_height(),k,segment,j==0)
                    buf=io.BytesIO()
                    im.save(buf,format='PNG')
                    parts.append(f'<img width="{round(im.width*.73)}" alt="原页局部 {j+1}" src="data:image/png;base64,{base64.b64encode(buf.getvalue()).decode()}">')
                a=f'<a href="{url}#page={pg}">{NAMES[d]}　{pg} / {r["seq"]}</a>'
                if r['n']!=pg:
                    a+=f'　<a href="{url}#page={r["n"]}">续 {r["n"]} / {r["digits"][0]["seq"]}</a>'
                if r['rid']:
                    a+=f'　<a href="reading.html#r{r["rid"]}">记录 {r["rid"]}</a>'
                cards.append(f'''<article id="p{d}-{pg}-{r['seq']}" data-doc="{d}" data-flow="{r['mode']}">
<div><div class="sample"><span>Ch</span> {escape(r['number'])}</div>{r['mode']}</div>
<div class="pics">{"".join(parts)}</div><div>{a}<br>对象 {r['obj']}　0xE9　提取为 é<br>
<small>{escape(r['subset'])}</small></div></article>''')
            bmp.close()
            page.close()
        doc.close()
    page=(OUT/'chapter-refs.template.html').read_text('utf8')
    font=base64.b64encode((OUT/'SimonCani-NPT.otf').read_bytes()).decode()
    (WORK/'chapter-refs.html').write_text(page.replace('@@FONT@@',font).replace('@@ROWS@@','\n'.join(cards)),encoding='utf8')
    print('Chapter ligatures',len(hits),'positions in 15 font objects, including 6 line breaks and 1 page break')


if __name__=='__main__':
    proof(Plan())

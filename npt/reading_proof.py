"""Render the actual occurrences referred to by the reading ledger (local only)."""
import base64, html, io, os, sqlite3
from collections import defaultdict
from pathlib import Path
from urllib.parse import quote
import pypdfium2 as pdfium
from PIL import Image,ImageFont,ImageDraw
from plan import ROOT,OUT,WORK,PDFS,Plan,read,sha

def b64(data):
    return base64.b64encode(data).decode('ascii')
def decode(text):
    return ''.join(chr(int(x[2:],16)) for x in text.split())
def picture(p,parts,pixels,k,height):
    bounds=[]
    for item in parts:
        x,y,em=item['x'],item['y'],item['em']
        ops=p.shapes[item['sid']]['ops']
        pts=[(x+v[-2]*em/1000,height-y-v[-1]*em/1000) for op,v in ops]
        bounds.extend(pts)
    x,y=zip(*bounds)
    cx,cy=(min(x)+max(x))/2,(min(y)+max(y))/2
    hh=max(10,(max(y)-min(y))/2+4)
    box=(cx-hh*5,cy-hh,cx+hh*5,cy+hh)
    crop=pixels.crop(tuple(round(v*k) for v in box)).convert('RGB')
    pen=ImageDraw.Draw(crop)
    center=crop.width//2
    h=crop.height
    for bottom in (False,True):
        a,b=(h-1,h-11) if bottom else (0,10)
        pen.polygon([(center-7,a),(center+7,a),(center,b)],fill='#b24623')
    buf=io.BytesIO()
    crop.save(buf,format='PNG')
    return b64(buf.getvalue())

def inline_image(image):
    buf=io.BytesIO()
    image.save(buf,format='PNG')
    return b64(buf.getvalue())


def markup(row,parts,pic,study,trial=None,choice=None):
    esc=html.escape
    kind=row['kind']
    cls='warn' if kind in ('分歧','异读') else 'book' if kind in ('项目码','原形码') else ''
    code=row['input_codes'];t=decode(code)
    sample=''
    if t:
        # Anchor otherwise isolated marks on a neutral letter for display only.
        import unicodedata
        if unicodedata.combining(t[0]) and len(t)==1:
            # A single span keeps the mark and its anchor in the same shaping run.
            sample='o'+t
            extra=' · 示范底字 o'
        else:sample=t;extra=''
        extra+=(' · '+row['features']) if row['features'] else ''
        style={'liga=0':' tied','ss01=1':' half','ss02=1':' phone','ss03=1':' dots','ss04=1':' graphs','ss05=1':' letter','ss06=1':' stacked','ss07=1':' spoken','ss08=1':' reduced','dlig=1':' abbrev','':''}[row['features']]
        sample='<div class="font'+style+'">'+esc(sample)+'</div><code>'+esc(code)+'</code>'+esc(extra)
        if choice:
            assert trial and choice.text==t
            from reading import codes
            extra_word=''
            if choice.word!=choice.text:
                extra_word=(f'<div class="font fixed">{esc(choice.word)}</div>'
                            f'<code>{codes(choice.word)}</code>')
            sample=(f'<small class="muted">记录 {row["id"]} · 本批输入 · {choice.mode}</small>'+sample+
                    f'<div class="copy"><button data-code="{codes(choice.word)}">复制到 Word</button>'+
                    (f'<button data-code="{code}">复制分解输入</button>' if extra_word else '')+
                    '</div>'+extra_word+
                    f'<details><summary>按坐标复排与各笔原形码</summary>'
                    f'<img loading="lazy" alt="按原页坐标复排" src="data:image/png;base64,{trial}">'
                    f'<code>{row["shape_codes"]}</code></details>')
    elif kind=='并列' and study and not row['shapes_in_NPT']:
        fallback=decode(row['shape_codes'])
        assert len(fallback)==2 and all(ord(g) in study for g in fallback)
        sample=f'<div class="font study">{" ".join(fallback)}</div><code>{row["shape_codes"]}</code>Study · 同格并列'
    elif kind=='仅校样' and study:
        fallback=decode(row['shape_codes'])
        assert len(fallback)==1 and ord(fallback) in study
        sample=f'<div class="font study">{esc(fallback)}</div><code>{row["shape_codes"]}</code>Study · 仅供对形'
    else:sample='<span class="muted">保留原页</span>'
    sources=' · '.join(f"#{x['sid']} / {x['obj']} / 0x{x['code']:02X}" for x in parts)
    key=' '.join('#'+str(s['sid']) for s in parts)
    num=row['id']
    page=row['page']
    url='../../'+quote(PDFS[1].relative_to(ROOT).as_posix())+'#page='+str(page)
    return f'''<tr id="r{num}" data-ref="{esc(row['reference'])}" data-kind="{kind}" data-shapes="{key}">
<td><b>{row['reference']}</b><br><a href="{url}">PDF {page} · 书 {row['printed_page']}</a><br><a href="#r{num}" class="seq">序号 {row['paint_seq']}</a></td>
<td><img loading="lazy" width="375" height="75" alt="书页 {row['printed_page']}，绘制 {row['paint_seq']}" src="data:image/png;base64,{pic}"><br><code>{sources}</code></td>
<td><span class="tag {cls}">{kind}</span><b>{esc(row['label'])}</b><br>{esc(row['note'])}</td>
<td>{sample}</td></tr>'''
def make():
    p=Plan()
    parts=defaultdict(list)
    with sqlite3.connect(WORK/'pages.sqlite') as db:
        db.row_factory=sqlite3.Row
        rows=db.execute('select * from readings order by page,cast(paint_seq as int)').fetchall()
        for r in db.execute('select * from reading_parts join evidence using(doc,page,seq,sid) order by reading_id,part'):
            parts[r['reading_id']].append(r)
    assert len(parts)==len(rows)
    import input_review
    choices=input_review.export(p,rows,parts)
    selected=[]
    proof_fonts={}
    content=[]
    from fontTools.ttLib import TTFont
    meta=read(WORK/'builds.json')
    font=(OUT/'SimonCani-NPT.otf').read_bytes()
    assert sha(font)==meta[0]['sha256']
    study={};studycss=''
    if len(meta)>1:
        raw=(WORK/'SimonCani-Study.otf').read_bytes()
        assert sha(raw)==meta[1]['sha256']
        study=TTFont(io.BytesIO(raw)).getBestCmap()
        studycss="@font-face{font-family:Study;src:url(data:font/otf;base64,"+b64(raw)+") format('opentype')}"
    doc=pdfium.PdfDocument(PDFS[1])
    k=5
    for page in sorted({r['page'] for r in rows}):
        pdf=doc[page-1];bitmap=pdf.render(scale=k,grayscale=True)
        pixels=bitmap.to_pil()
        for r in rows:
            if r['page']!=page:continue
            group=parts[r['id']]
            if r['id'] in choices:
                original,sample=input_review.render(p,group,pixels,k,pdf.get_height(),proof_fonts)
                entry=markup(r,group,inline_image(original),study,inline_image(sample),choices[r['id']])
                content.append(entry)
                selected.append(entry)
            else:
                content.append(markup(r,group,picture(p,group,pixels,k,pdf.get_height()),study))
        bitmap.close();pdf.close()
    summary(doc)
    half_sheet(doc,p,parts)
    from phone_proof import phone_sheet,nasal_sheet
    phone_sheet(doc,p,parts)
    nasal_sheet(doc,p,parts)
    from stop_proof import stop_proof
    stop_proof(doc,p,parts)
    from series_proof import series_proof
    series_proof(doc,p,parts)
    from phonic_proof import phonic_proof
    phonic_proof(doc,p,parts)
    doc.close()
    from finish_proof import finish_proof
    finish_proof(p)
    from chapter_refs import proof as chapter_proof
    chapter_proof(p)
    from scope_proof import scope_proof
    scope_proof(p)
    source=(OUT/'reading.template.html').read_text('utf8')
    source=source.replace('@@FONT@@',b64(font)).replace('@@STUDYCSS@@',studycss)
    short=(source[:source.index('<h1>')].replace('NPT 逐处核对','NPT 原书例组输入')+(OUT/'inputs.fragment.html').read_text('utf8')+
           source[source.index('<table>'):source.index('for(const [id,kind]')]+
           'filter();</script></html>')
    short=short.replace('const hit=','const hit=/^\\d+$/.test(q)?r.id==="r"+q:')
    assert len(selected)==244
    (WORK/'inputs.html').write_text(short.replace('@@ROWS@@','\n'.join(selected)).replace('@@TOTAL@@',str(len(selected))),encoding='utf8')
    source=source.replace('@@ROWS@@','\n'.join(content)).replace('@@TOTAL@@',str(len(rows)))
    (WORK/'reading.html').write_text(source,encoding='utf8')
    print('Occurrence proof',len(rows),'rows',len(source),'characters')

def half_sheet(doc,p,parts):
    """Pairs from 8.10. Direct addresses are tested against ss01 by HarfBuzz."""
    from plan import HALF,BREVE_CENTRES
    grouped={r['sid']:r for group in parts.values() for r in group
             if r['page']==53 and r['sid'] in p.half_bases}
    assert len(grouped)==30
    fontdir=Path(os.environ.get('WINDIR',r'C:\Windows'))/'Fonts'
    def font(n,bold=False):
        return ImageFont.truetype(str(fontdir/('msyhbd.ttc' if bold else 'msyh.ttc')),n)
    im=Image.new('RGB',(1380,1068),'#f4f5ef')
    ink='#193733';green='#006354';rust='#a84120';grey='#4d6460'
    draw=ImageDraw.Draw(im)
    def txt(x,y,t,n=22,color=ink,b=False):
        draw.text((x,y),t,font=font(n,b),fill=color,anchor='lm')
    txt(37,49,'第 8 章    /    30 个半圆唇形式',35,ink,True)
    txt(1114,52,'SimonCani  0.180',23,green,True)
    txt(38,111,'每格左侧是图 8.10 的原页，右侧是测试版实排。编号按项目顺序。',21,grey)
    txt(962,111,'橙点标出用上游字形重组的 11 项。',20,rust)
    page=doc[52];k=6
    bmp=page.render(scale=k,grayscale=True);img=bmp.to_pil()
    npt=ImageFont.truetype(str(OUT/'SimonCani-NPT.otf'),72)
    for slot,sid in HALF.items():
        col=int(slot[1]);row=ord(slot[0])-65
        a=36+col*263;b=159+row*130
        draw.rectangle((a,b,a+255,b+121),fill='white')
        txt(a+14,b+26,slot,19,grey,True)
        if sid in BREVE_CENTRES:draw.ellipse((a+50,b+22,a+60,b+32),fill=rust)
        r=grouped[sid];em=r['em'];x=r['x'];y=page.get_height()-r['y']
        w=p.shapes[sid]['width']/1000
        above=.70 if slot in ('A0','A1','A2') else .50
        clip=img.crop(tuple(round(v*k) for v in (x-.03*em,y-above*em,x+em*(w+.03),y+.30*em)))
        im.paste(clip.resize((round((w+.06)*72),round((above+.30)*72)),Image.Resampling.LANCZOS),(a+87-round((w+.06)*36),b+86-round(above*72)))
        draw.line((a+136,b+32,a+136,b+103),fill='#cfddd6')
        draw.text((a+193,b+86),chr(p.rows[sid]['cp']),font=npt,fill=green,anchor='ms')
    txt(37,979,'输入底字和 U+032E，开启 ss01。A1 的倒置 i 使用上方反弧。',21,green,True)
    txt(37,1030,'MAIN    /    PDF 第 53 页，书页 133。图 8.21 在书页 145 按不圆唇、半圆唇、圆唇的顺序重列了同一组字形。',19,grey)
    im.save(WORK/'half-rounded.png')
    bmp.close();page.close()

def summary(doc):
    fontdir=Path(os.environ.get('WINDIR',r'C:\Windows'))/'Fonts'
    def font(n,bold=False):
        return ImageFont.truetype(str(fontdir/('msyhbd.ttc' if bold else 'msyh.ttc')),n)
    im=Image.new('RGB',(1480,1024),'#f4f5ef')
    ink='#193733';green='#006354';rust='#a84120';grey='#4d6460'
    draw=ImageDraw.Draw(im)
    def txt(x,y,t,n=22,color=ink,b=False):
        draw.text((x,y),t,font=font(n,b),fill=color,anchor='lm')
    txt(46,55,'SimonCani    /    第 7 章的四处图文分歧',38,ink,True)
    txt(1170,58,'NPT    /    0.180',24,green,True)
    txt(48,116,'以下均为 PDF 原页局部。右列按正文记音，保留左侧的原图字形和标签供复核。',23,grey)
    for x,t in [(50,'图 7.1    /    书页 82'),(548,'§7.28    /    书页 100'),(1032,'正文读法')]:
        txt(x,185,t,24,green,True)
    k=5
    def render(n):
        pg=doc[n-1];bm=pg.render(scale=k,grayscale=True)
        page=bm.to_pil().copy()
        bm.close();pg.close()
        return page
    chart,prose=render(2),render(20)
    def crop(page,left,right,base,x,y):
        top=7.05 if base==276.22 else 9.9
        region=page.crop(tuple(round(v*k) for v in (left,842-base-top,right,842-base+3.2)))
        w=round((right-left)*3.25)
        im.paste(region.resize((w,round((top+3.2)*3.25)),Image.Resampling.LANCZOS),(x,y-round(top*3.25)+8))
    for i,(base,right,caption,desc) in enumerate([
        (321.19,(80,204,410.48),'低升调    o + U+1DC5','同一字形 #918，图中英文标签有误。'),
        (308.12,(269,411,410.48),'升降调    o + U+1DC8','图中 #919 与正文 #1129 折线方向相反。'),
        (286.31,(361,417.5,395.36),'升阶    U+A71B','向上箭头在图中标成降阶。'),
        (276.22,(263,337,395.36),'降阶    U+A71C','向下箭头在图中标成升阶。')]):
        y=220+i*156
        draw.rectangle((35,y,1444,y+144),fill='white')
        crop(chart,419 if i<2 else 300,534 if i<2 else 396,base,49,y+71)
        crop(prose,*right,549,y+71)
        txt(1031,y+49,caption,25,green,True)
        txt(1031,y+97,desc,18,grey)
    txt(50,898,'还要保留 #919',23,rust,True)
    crop(prose,443,501,289.48,294,898)
    txt(545,898,'正文把它列在额外组合中。需复刻其形时，可试用 o + U+1DC9。',22,ink)
    txt(50,974,'MAIN    /    PDF 第 2、20 页      ·      逐项定位可查 reading.html      ·      请勿将图表标签批量应用于全书。',20,grey)
    im.save(WORK/'chapter7.png')

if __name__=='__main__':make()

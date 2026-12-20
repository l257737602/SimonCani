"""Compare the current 35 additions to MAIN after CFF serialization."""
import csv,os
from pathlib import Path
from PIL import Image,ImageDraw,ImageFont,ImageChops
from fontTools.ttLib import TTFont
from components import RECIPES,CONSONANT_FORMS
from phone_draw import ARCHES,DRAWN
from plan import OUT,WORK,u
from match import outlines,image

def metrics(p,ids,minimum=None):
    path=OUT/'SimonCani-NPT.otf'
    cmap=TTFont(path).getBestCmap()
    glyphs=dict(outlines(path))
    result={}
    for s in ids:
        row=p.rows[s]
        width,ops=glyphs[cmap[row['cp']]]
        sh=p.shapes[s]
        assert width==sh['width'] and row['source']!='PDF'
        # The same baseline, em size and ink centering as the matching tool.
        # Difference in vertical extent, counters and extra strokes matter.
        a,b=[image(o,.5,(720,780)).convert('L') for o in (sh['ops'],ops)]
        score=1-ImageChops.difference(a,b).histogram()[255]/(a.histogram()[255]+b.histogram()[255])
        assert score>=(minimum if minimum is not None else .92 if s in DRAWN else .98),(s,score)
        result[s]=score
    return result

def phone_sheet(doc,p,parts):
    ids=sorted([*RECIPES,*ARCHES,*DRAWN])
    score=metrics(p,ids)
    target={}
    for group in parts.values():
        for r in group:
            if 69<=r['page']<=94:target.setdefault(r['sid'],r)
    assert len(ids)==35 and set(ids)<=set(target)
    with (OUT/'phone-forms.tsv').open('w',encoding='utf-8-sig',newline='') as fp:
        writer=csv.writer(fp,delimiter='\t',lineterminator='\n')
        writer.writerow('shape_id shape_code source input input_codes feature page seq width dice_500'.split())
        for s in sorted(set(ids)|set(CONSONANT_FORMS)):
            text=CONSONANT_FORMS.get(s,'')
            row=p.rows[s];r=target[s]
            writer.writerow([s,u(row['cp']),row['source'],text,' '.join(u(ord(c)) for c in text),
                'ss02=1' if text else '',r['page'],r['seq'],p.shapes[s]['width'],
                f'{score[s]:.5f}' if s in score else ''])
    fontdir=Path(os.environ.get('WINDIR',r'C:\Windows'))/'Fonts'
    def font(n,bold=False):
        return ImageFont.truetype(str(fontdir/('msyhbd.ttc' if bold else 'msyh.ttc')),n)
    paper='#f4f5ef';ink='#193733';green='#006354';rust='#a84120';grey='#4d6460'
    out=Image.new('RGB',(1380,1240),paper)
    pen=ImageDraw.Draw(out)
    def text(x,y,t,n=20,color=ink,b=False):
        pen.text((x,y),t,font=font(n,b),fill=color,anchor='lm')
    text(37,52,'第 9 章与图 10.1    /    新增辅音字形',35,ink,True)
    text(1114,54,'SimonCani  0.180',23,green,True)
    text(37,113,'每格左侧是原页局部，右侧是主测试版。下方标出 PDF 页序和绘制序号。',21,grey)
    text(969,113,'橙点标出局部重绘的 13 项。',20,rust)
    size=73;k=7
    npt=ImageFont.truetype(str(OUT/'SimonCani-NPT.otf'),size)
    for pg in sorted({target[s]['page'] for s in ids}):
        page=doc[pg-1];bmp=page.render(scale=k,grayscale=True);im=bmp.to_pil()
        for i,s in enumerate(ids):
            r=target[s]
            if r['page']!=pg:continue
            left=36+(i%5)*263;top=156+(i//5)*145
            pen.rectangle((left,top,left+255,top+136),fill='white')
            text(left+13,top+22,'#'+str(s),16,grey,True)
            if s in DRAWN:pen.ellipse((left+109,top+11,left+118,top+20),fill=rust)
            text(left+13,top+118,f"{pg} / {r['seq']}",15,grey)
            text(left+160,top+118,u(p.rows[s]['cp']),15,green)
            pen.line((left+136,top+25,left+136,top+105),fill='#cfddd6')
            x=r['x'];y=page.get_height()-r['y'];em=r['em']
            points=[v[-2:] for _,v in p.shapes[s]['ops']]
            xx,yy=zip(*points)
            ax=(min(xx)-17)/1000;bx=(max(xx)+17)/1000
            ay=(min(yy)-17)/1000;by=(max(yy)+17)/1000
            clip=im.crop(tuple(round(a*k) for a in (x+em*ax,y-em*by,x+em*bx,y-em*ay)))
            clip=clip.resize((round((bx-ax)*size),round((by-ay)*size)),Image.Resampling.LANCZOS)
            out.paste(clip,(left+85-clip.width//2,top+83-round(by*size)))
            pen.text((left+194,top+83),chr(p.rows[s]['cp']),font=npt,fill=green,anchor='ms')
        bmp.close();page.close()
    text(37,1200,'黑色与绿色的细节可能有差别。编号对应 readings.tsv，字形码仅供项目内对形。',20,grey)
    out.save(WORK/'chapter9.png')
    print('Consonant additions',len(ids),'minimum silhouette score',round(min(score.values()),5))


def nasal_sheet(doc,p,parts):
    """Show disagreements directly from the two printed pages, no replacement font."""
    with (OUT/'nasals.tsv').open(encoding='utf-8-sig') as fp:
        rows=[r for r in csv.DictReader(fp,delimiter='\t') if r['same_shape']=='0']
    assert len(rows)==7
    by={(r['page'],r['seq']):r for group in parts.values() for r in group}
    ink='#193733';green='#006354';rust='#a84120';grey='#4d6460'
    out=Image.new('RGB',(1180,1156),'#f4f5ef')
    pen=ImageDraw.Draw(out)
    fontdir=Path(os.environ.get('WINDIR',r'C:\Windows'))/'Fonts'
    def text(x,y,t,n=21,color=ink,b=False):
        face=ImageFont.truetype(str(fontdir/('msyhbd.ttc' if b else 'msyh.ttc')),n)
        pen.text((x,y),t,font=face,fill=color,anchor='lm')
    text(36,49,'鼻音的正文与配图',36,ink,True)
    text(895,51,'§10.2    /    108 组对照',22,green,True)
    text(36,111,'101 对主符号的轮廓与字宽一致。以下 7 对有差异，两侧均为原页局部。',21,grey)
    text(52,174,'分组与正文名称',20,grey,True)
    text(376,174,'正文列表',20,green,True)
    text(777,174,'发音图',20,rust,True)
    for i,r in enumerate(rows):
        top=202+i*119
        pen.rectangle((36,top,1144,top+110),fill='white')
        text(53,top+35,'§'+r['section'],17,grey)
        text(53,top+73,r['label'],22,ink,True)
        pen.line((750,top+17,750,top+94),fill='#cfddd6')
    k=8;size=81
    for pg in range(96,101):
        page=doc[pg-1];bmp=page.render(scale=k,grayscale=True);src=bmp.to_pil()
        for i,row in enumerate(rows):
            top=202+i*119
            for name,x,color in [('list',377,green),('figure',778,rust)]:
                if int(row[name+'_page'])!=pg:continue
                q=int(row[name+'_seq']);s=int(row[name+'_sid'])
                r=by[pg,q]; assert r['sid']==s
                xx,yy=zip(*(v[-2:] for _,v in p.shapes[s]['ops']))
                l,h=(min(xx)-18)/1000,(max(xx)+18)/1000
                a,b=(min(yy)-20)/1000,(max(yy)+20)/1000
                y=page.get_height()-r['y'];em=r['em']
                clip=src.crop(tuple(round(t*k) for t in (r['x']+em*l,y-em*b,r['x']+em*h,y-em*a)))
                clip=clip.resize((round((h-l)*size),round((b-a)*size)),Image.Resampling.LANCZOS)
                out.paste(clip,(x+54-clip.width//2,top+72-round(size*b)))
                text(x+125,top+36,row[name+'_no'].zfill(2)+'     /     #'+str(s),21,color,True)
                text(x+125,top+75,f'PDF {pg}     序号 {q}',18,grey)
        bmp.close();page.close()
    text(36,1070,'§10.2.2 标题写 23 项。列表编号 40 至 63，配图编号 39 至 62，实际各有 24 项。',20,ink,True)
    text(36,1116,'同组按顺序配对，保留两边的原编号。第 3 组重新从 61 起排。',19,grey)
    out.save(WORK/'nasals.png')

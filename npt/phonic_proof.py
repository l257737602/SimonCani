"""Render document evidence beside the compiled NPT additions. Local output only."""
import csv
from collections import defaultdict
from PIL import Image,ImageFont
from plan import OUT,WORK,u
from phone_proof import metrics
from stop_proof import sheet,INK,GREEN,GREY,RUST
from phonic_draw import WIDTHS,BRACKETS,CELLS
from phonics import BOX_LABELS

LABELS={
    2779:'双点与锐音符',2845:'双点与长音符',2781:'斜体 ǒ',2782:'斜体 ǔ',2784:'上圈形',
    2799:'下圈形',2838:'不展唇',1577:'不圆唇',2877:'成音节',2881:'成音节响音',
    2871:'前移',2872:'后移',2873:'较紧',2874:'较松',2929:'下三角形',
    2936:'高位右尖号',2937:'低位右尖号',403:'左尖括号',404:'右尖括号',3079:'舌位缩小',
    3083:'咽峡化',3084:'下颌僵硬',3085:'双唇僵硬',3088:'去鼻化',
    3089:'去鼻化',3090:'去鼻化',3091:'去鼻化',3095:'中声区扩展',3096:'明亮度',
    **BOX_LABELS,
}


def phonic_proof(doc,p,parts):
    ids=list(LABELS)
    assert len(ids)==50 and set(ids)==set(WIDTHS|BRACKETS)
    scores=metrics(p,ids,.96)
    samples={}
    by={}
    for group in parts.values():
        for r in group:
            s,pg,q=r['sid'],r['page'],r['seq']
            by[pg,q]=r
            if pg<146 or s not in LABELS:
                continue
            # Prefer isolated illustrations to a shared edge inside a row.
            if s in CELLS and pg==154 and r['em']>20:
                continue
            if s==3096 and pg!=227:
                continue
            if s in BRACKETS and pg!=219:
                continue
            samples.setdefault(s,r)
    vowel_dots(doc,p,by)
    assert set(samples)==set(ids)
    with (OUT/'phonic-forms.tsv').open('w',encoding='utf-8-sig',newline='') as f:
        w=csv.writer(f,delimiter='\t',lineterminator='\n')
        w.writerow('shape_id shape_code source label page seq reading_id object byte extracted_as width dice_500'.split())
        for s in ids:
            r=samples[s]
            w.writerow([s,u(p.rows[s]['cp']),p.rows[s]['source'],LABELS[s],r['page'],r['seq'],
                        r['reading_id'],r['obj'],f"0x{r['code']:02X}",' '.join(u(ord(t)) for t in r['raw']),
                        p.shapes[s]['width'],f'{scores[s]:.5f}'])
    board,pen,label=sheet(1512,2024)
    label(36,54,'第 11–14 章   /   50 个新增字形',36,INK,True)
    label(1227,55,'SimonCani  0.180',23,GREEN,True)
    label(37,114,'左为原页局部，右为编译后的字体。每格下方标注 PDF 页序、绘制序号和原形码。',23,GREY)
    label(37,1977,'图 11.5 以波线表示振动。图 14.2、14.3 使用点阵。试排时每格前进 311 单位，两个相邻格共用一条边。',20,GREY)

    # One ordinary ligature and four different meanings of the same decoded
    # byte. Each example is cropped from the page at its own font size.
    examples=[
        (168,222,333,'章号缩写','输入 Ch，只对此处启用 dlig。'),
        (146,1374,2777,'下带竖线的 z','英语转写中的成音节符号。'),
        (167,1212,1122,'半低调','§11.22 的强重音调示例。'),
        (171,1941,201,'右单尖引号','位于音节性表的文字标签内。'),
        (180,2111,2960,'半低平调','图 12.3 首行第四格。')]
    guide,g,txt=sheet(1440,1150)
    txt(38,55,'章号 Ch 和复制出来的 Ç',36,INK,True)
    txt(1153,55,'SimonCani  0.180',23,GREEN,True)
    txt(39,111,'同一个提取值可能对应不同的印形。原页局部的橙色三角指向本次核对的位置。',22,GREY)
    for x,t in [(52,'PDF 页序与绘制序号'),(342,'原页局部'),(798,'提取值'),(934,'试排'),(1051,'此处的读法')]:
        txt(x,177,t,20,GREY,True)
    txt(40,1053,'MAIN 的 46 处章号连字均为 #333，分布在 7 个字体对象中。本次解析得到 é，其他阅读器的结果可能不同。',20,GREY)
    txt(40,1100,'其余四例均来自第 11–14 章。字节同为 0xC7，须按各自的字体对象与原页确认。',20,GREY)
    npt=ImageFont.truetype(str(OUT/'SimonCani-NPT.otf'),76)
    render=defaultdict(list)
    for i,s in enumerate(ids):
        r=samples[s]
        render[r['page']].append((i,s,r))
    for pg,*_ in examples:
        render.setdefault(pg,[])
    for pg,entries in sorted(render.items()):
        pdf=doc[pg-1]
        k=8
        bm=pdf.render(scale=k,grayscale=True)
        pix=bm.to_pil()
        h=pdf.get_height()
        def crop(r,x0,y0,x1,y1,size):
            x,y,em=r['x'],h-r['y'],r['em']
            coords=(x+x0*em,y-y1*em,x+x1*em,y-y0*em)
            img=pix.crop(tuple(round(v*k) for v in coords))
            return img.resize((round((x1-x0)*size),round((y1-y0)*size)),Image.Resampling.LANCZOS)
        def display(draw,s,cx,base):
            char=chr(p.rows[s]['cp'])
            x0,_,x1,_=draw.textbbox((0,0),char,font=npt,anchor='ls')
            draw.text((round(cx-(x1+x0)/2),base),char,anchor='ls',fill=GREEN,font=npt)
        for i,s,r in entries:
            x,y=36+i%5*290,158+i//5*179
            pen.rectangle((x,y,x+280,y+169),fill='white')
            label(x+15,y+22,'#'+str(s),18,GREY,True)
            label(x+95,y+22,LABELS[s],18,INK,True)
            pen.line((x+140,y+42,x+140,y+129),fill='#d3dfd8')
            xs,ys=zip(*(v[-2:] for k1,v in p.shapes[s]['ops']))
            top=max(ys)/1000+.02
            img=crop(r,min(xs)/1000-.012,min(ys)/1000-.02,max(xs)/1000+.012,top,76)
            board.paste(img,(x+70-img.width//2,y+106-round(top*76)))
            display(pen,s,x+210,y+106)
            label(x+17,y+148,f"{pg} / {r['seq']}",16,GREY)
            label(x+164,y+148,u(p.rows[s]['cp']),16,GREEN)
        for i,(page,q,s,title,note) in enumerate(examples):
            if page!=pg:
                continue
            r=by[page,q]
            assert r['sid']==s and r['raw']==('é' if i==0 else 'Ç')
            y=207+i*160
            g.rectangle((35,y,1405,y+150),fill='white')
            txt(53,y+40,f"第 {pg} 页    /    {q}",23,INK,True)
            txt(53,y+80,f"对象 {r['obj']}     0x{r['code']:02X}",18,GREY)
            txt(53,y+114,'#'+str(s)+'    '+u(p.rows[s]['cp']),17,GREEN)
            cx=p.shapes[s]['width']/2000
            strip=crop(r,cx-4.1,-.47,cx+4.1,.94,51)
            guide.paste(strip,(338,y+41))
            g.polygon([(540,y+27),(554,y+27),(547,y+40)],fill=RUST)
            g.polygon([(540,y+129),(554,y+129),(547,y+116)],fill=RUST)
            txt(817,y+72,r['raw'],42,RUST)
            display(g,s,953,y+98)
            txt(1051,y+52,title,23,INK,True)
            txt(1051,y+99,note,18,GREY)
        bm.close()
        pdf.close()
    board.save(WORK/'phonics.png')
    guide.save(WORK/'chapter-signs.png')
    print('Phonic additions',len(ids),'minimum silhouette score',min(scores,key=scores.get),round(min(scores.values()),5))

def vowel_dots(doc,p,by):
    # Four neighbouring examples on the same baseline, including a dot
    # above the last letter. Keep the raw values as evidence, never inputs.
    samples=[by[44,q] for q in (260,263,266,269)]
    assert [r['sid'] for r in samples]==[1475,545,546,1476]
    assert [r['raw'] for r in samples]==['È','A','e','¥']
    result=metrics(p,[1476],.99)
    out,pen,label=sheet(1180,630)
    label(38,49,'§8.11    格内中央的四个例字',32,INK,True)
    label(849,51,'MAIN 第 44 页    /    书页 124',19,GREY)
    label(39,106,'最后一个字母 y 的点印在上方。直接复制得到的四个字符都不能作为这里的输入。',21,GREY)
    pdf=doc[43]
    r=samples[0]
    h=pdf.get_height()
    scale=12
    y=h-r['y']
    clip=(r['x']-5,y-11,samples[-1]['x']+12,y+5)
    bm=pdf.render(scale=scale,grayscale=True,
        crop=(clip[0],h-clip[3],pdf.get_width()-clip[2],clip[1]))
    original=bm.to_pil().copy()
    bm.close()
    pdf.close()
    original=original.resize((492,round(492*original.height/original.width)),Image.Resampling.LANCZOS)
    pen.rectangle((38,146,1142,327),fill='white')
    label(67,177,'原页印形',19,GREY,True)
    out.paste(original,(55,189))
    label(660,177,'主版原形码试排',19,GREEN,True)
    face=ImageFont.truetype(str(OUT/'SimonCani-NPT.otf'),94)
    for j,r in enumerate(samples):
        pen.text((713+106*j,273),chr(p.rows[r['sid']]['cp']),anchor='ms',fill=GREEN,font=face)
    for x,t in [(55,'序号'),(289,'提取值'),(495,'输入码位'),(913,'点的位置')]:
        label(x,367,t,19,GREY,True)
    for j,(sample,letter) in enumerate(zip(samples,'eaiy',strict=True)):
        y=410+j*46
        if j%2==0:pen.rectangle((38,y-20,1142,y+20),fill='white')
        label(55,y,str(sample['seq'])+'     #'+str(sample['sid']),19)
        label(307,y,sample['raw'],22,RUST)
        label(495,y,u(ord(letter))+('    U+0307    或 U+1E8F' if j==3 else '    U+0323'),20,GREEN)
        label(913,y,'上方' if j==3 else '下方',19,GREEN,j==3)
    label(39,599,'#1476 字宽为 463。上点和下点保留各自的常规输入，未对整类字符添加替换规则。',18,GREY)
    out.save(WORK/'vowel-dots.png')
    print('Dotted y, §8.11',round(result[1476],5))

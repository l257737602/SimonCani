"""Small print proof from PDFium and the compiled OpenType font."""
import base64,io,os,sqlite3
from pathlib import Path
from PIL import Image,ImageFont,ImageDraw
import pypdfium2 as pdfium
from plan import OUT,WORK,PDFS,read,u
from snippets import firsts


def sheet(p,cards,table,VOICE):
    folder=Path(os.environ.get('WINDIR',r'C:\Windows'))/'Fonts'
    def f(n,bold):
        return ImageFont.truetype(str(folder/('msyhbd.ttc' if bold else 'msyh.ttc')),n)
    def npt(n):
        return ImageFont.truetype(str(OUT/'SimonCani-NPT.otf'),n,layout_engine=ImageFont.Layout.BASIC)
    def pic(data):
        return Image.open(io.BytesIO(base64.b64decode(data))).convert('RGB')
    ink='#183c36';teal='#006554';grey='#536861';rust='#a53a1d'
    im=Image.new('RGB',(1520,1328),'#f2f5ef')
    d=ImageDraw.Draw(im)
    def txt(x,y,t,n=22,c=ink,bold=False,anchor='lm'):
        d.text((x,y),t,fill=c,font=f(n,bold),anchor=anchor)
    d.rectangle((0,0,1520,115),fill=ink)
    txt(48,55,'SimonCani   /   从原页核对输入',39,'white',True)
    txt(1468,56,'NPT    0.190     ·     复核 0.170 新增的 365 形',23,'#bdeada',True,'rm')
    txt(50,158,'01    提取值和纸面字形',26,teal,True)
    for x,t in [(553,'FIRST 原页局部'),(839,'提取'),(994,'主版'),(1152,'排印建议')]:
        txt(x,158,t,20,grey,False,'mm' if x<1100 else 'lm')
    cases={c['id']:c for c in cards if c['id'] in (321,323)}
    r=p.by[333][0];uid=r['uid']
    cases[333]=dict(cp=p.rows[333]['cp'],clip=read(WORK/'snippets.json')[uid],page=r['first'],
                    obj=r['obj'],seq=firsts()[uid][2],raw=r['raw'],byte=f"0x{r['code']:02X}")
    for i,(s,note) in enumerate([(321,'斜线向右上，输入 í'),(323,'人名保留 é'),(333,'章号输入 Ch，选用 dlig')]):
        r=cases[s];y=236+i*107
        d.rectangle((38,y-50,1482,y+50),fill='white')
        txt(55,y-17,f"#{s}   /   第 {r['page']} 页 · 序号 {r['seq']}",21,ink,True)
        txt(55,y+19,f"对象 {r['obj']}   ·   {r['byte']}",18,grey)
        x=553
        img=pic(r['clip']).resize((364,91),Image.Resampling.LANCZOS)
        im.paste(img.crop((0,21,364,71)),(x-182,y-25))
        d.polygon([(x-7,y-41),(x+7,y-41),(x,y-30)],fill=rust)
        d.polygon([(x-7,y+41),(x+7,y+41),(x,y+30)],fill=rust)
        txt(839,y-8,r['raw'],40,rust,False,'mm')
        txt(839,y+29,u(ord(r['raw'])),16,grey,False,'mm')
        d.text((994,y+12),chr(r['cp']),font=npt(54),fill=teal,anchor='ms')
        txt(994,y+29,u(r['cp']),16,grey,False,'mm')
        txt(1152,y,note,21)
    txt(50,552,'02    §7.32 双向对照',26,teal,True)
    txt(322,552,'MAIN 原页',20,grey)
    txt(899,552,'主版按原页坐标重排',20,grey)
    rows={key:lines for key,pg,lines in table}
    y=631
    for key in ('23-007','24-002','24-068','24-101'):
        for j,(col,line,orig,sample,marks) in enumerate(rows[key]):
            d.rectangle((38,y-42,1482,y+42),fill='white')
            txt(54,y,('续行' if j else key),20,rust if key=='24-068' else ink,True)
            txt(151,y,f'栏 {col}  ·  行 {line}',18,grey)
            for x,data in [(314,orig),(891,sample)]:
                part=pic(data)
                w=556;h=round(part.height*w/part.width)
                im.paste(part.resize((w,h),Image.Resampling.LANCZOS),(x,y-h//2))
            y+=89
    txt(53,1046,'书页 104 的第二栏末条 24-068 续到第三栏首行。两行合为一条，右侧的各个斜体写法均保留。',20,grey)
    txt(50,1113,'03    图 4.4 的 14 个小图格',26,teal,True)
    txt(496,1113,'每组左为 FIRST 第 61 页原图，右为字体实排。G1 至 G4 的波线位置各不相同。',20,grey)
    d.rectangle((38,1153,1482,1300),fill='white')
    with sqlite3.connect(WORK/'pages.sqlite') as db:
        pos={s:(x,y,e) for s,x,y,e in db.execute('select sid,x,y,em from evidence where doc=0 and page=61 and em>17.8')}
    assert pos.keys()==VOICE.keys()
    doc=pdfium.PdfDocument(PDFS[0]);page=doc[60];k=6
    bm=page.render(scale=k,grayscale=True);pdf=bm.to_pil()
    for i,(s,label) in enumerate(VOICE.items()):
        mid=89+i*103
        txt(mid,1176,label,18,ink,True,'mm')
        x,y,em=pos[s]
        left=round(k*x);base=round(k*(page.get_height()-y))
        rise=90 if s==735 else 78
        box=pdf.crop((left-3,base-rise,left+39,base+28))
        h=round((rise+28)*77/(k*em))
        im.paste(box.resize((30,h),Image.Resampling.LANCZOS),(mid-35,1270-h))
        d.text((mid+9,1250),chr(p.rows[s]['cp']),font=npt(77),fill=teal,anchor='ls')
        txt(mid,1282,'#'+str(s),15,grey,False,'mm')
    pdf.close();bm.close();page.close();doc.close()
    im.save(WORK/'scope-highlights.png')



def contrast_sheet(p):
    """Eighteen letter pairs on p.108. Pair 14 actually crosses a line."""
    from contrast_draw import PAIRS,RIGHT,ALTERNATES
    folder=Path(os.environ.get('WINDIR',r'C:\Windows'))/'Fonts'
    def f(n,b=False):
        return ImageFont.truetype(str(folder/('msyhbd.ttc' if b else 'msyh.ttc')),n)
    ink='#173d37';teal='#006554';grey='#506761';rust='#a13b1c'
    im=Image.new('RGB',(1540,1290),'#f2f5ef')
    d=ImageDraw.Draw(im)
    def txt(x,y,t,n=22,c=ink,b=False,align='lm'):
        d.text((x,y),t,font=f(n,b),fill=c,anchor=align)
    d.rectangle((0,0,1540,117),fill=ink)
    txt(43,56,'§7.40    /    音标与近形字母',38,'white',True)
    txt(1497,58,'SimonCani NPT     0.190     ·     MAIN   28    /    书页 108',21,'#d0ebe3',True,'rm')
    txt(43,157,'每组左侧为音标，右侧为希腊字母（1–12）或西里尔字母（13–18）。绿色样字直接使用对应的字形地址。',22)
    for x in (36,782):
        for dx,label in ((27,'组'),(147,'原页'),(324,'主版'),(465,'右侧提取值'),(619,'右侧输入')):
            txt(x+dx,219,label,19,grey,True,'mm')
    main=ImageFont.truetype(str(OUT/'SimonCani-NPT.otf'),54,layout_engine=ImageFont.Layout.BASIC)
    with sqlite3.connect(WORK/'pages.sqlite') as db:
        db.row_factory=sqlite3.Row
        items={r['seq']:r for r in db.execute(
            'select * from evidence where doc=1 and page=28 and seq between 317 and 474')}
    doc=pdfium.PdfDocument(PDFS[1]);page=doc[27];k=9
    bm=page.render(scale=k,grayscale=True);pdf=bm.to_pil()
    def clip(a,b):
        left=items[a];right=items[b]
        assert abs(left['y']-right['y'])<.05
        base=page.get_height()-left['y']
        end=right['x']+right['em']*p.shapes[right['sid']]['width']/1000
        box=pdf.crop(tuple(round(z*k) for z in (left['x'],base-10.95,end,base+4.1)))
        return box.resize((round(box.width*4.4/k),66),Image.Resampling.LANCZOS)
    for i,(q1,s1,q2,s2) in enumerate(PAIRS):
        x=36+(i//9)*746;y=295+(i%9)*97
        assert items[q1]['sid']==s1 and items[q2]['sid']==s2
        assert (items[q1-1]['sid'],items[q2+1]['sid'])==(309,314)
        d.rectangle((x,y-45,x+721,y+45),fill='white')
        special=i in (3,8,9,13)
        if special:d.rectangle((x,y-45,x+4,y+45),fill=rust)
        txt(x+27,y,str(i+1),18,rust if special else grey,True,'mm')
        if i==13:
            a,b=clip(q1-1,q1+1),clip(q2,q2+1)
            im.paste(a,(x+143-a.width,y-33))
            d.line((x+147,y-28,x+147,y+28),fill=rust,width=2)
            im.paste(b,(x+152,y-33))
        else:
            a=clip(q1-1,q2+1)
            im.paste(a,(x+147-a.width//2,y-33))
        text=chr(p.rows[309]['cp'])+chr(p.rows[s1]['cp'])+', '+chr(p.rows[s2]['cp'])+']'
        d.text((x+324,y+11),text,font=main,fill=teal,anchor='ms')
        txt(x+465,y-11,items[q2]['raw'],28,rust,False,'mm')
        txt(x+465,y+22,'#'+str(s2),16,grey,False,'mm')
        txt(x+619,y-12,u(ord(RIGHT[s2])),20,ink,True,'mm')
        txt(x+619,y+21,'启用 ss05' if s2 in ALTERNATES else '直接输入',17,teal,False,'mm')
    txt(45,1164,'第 4 组的两个 β 都能用 U+03B2 表示。启用 ss05 后，右侧字母的下伸笔形状改变。第 9、10 组的右侧均为 μ。',21)
    txt(45,1211,'第 14 组在原页换行，细线标出断处。两边提取结果都是 k，左侧用拉丁字母 U+006B，右侧用西里尔字母 U+043A。',21)
    txt(45,1254,'查阅 contrasts-740.tsv 可定位两侧的绘制序号和输入码。仅对右侧标注 ss05 的单个字母启用此特性。',18,grey)
    pdf.close();bm.close();page.close();doc.close()
    im.save(WORK/'contrasts-740.png')

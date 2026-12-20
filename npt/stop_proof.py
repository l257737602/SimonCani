"""Compare the printed lists, numbered orograms and the compiled CFF outlines."""
import csv,os
from pathlib import Path
from functools import lru_cache
from PIL import Image,ImageDraw,ImageFont
from sign_draw import WIDTHS as SIGN_WIDTHS
from stop_index import collect,index
from stop_draw import WIDTHS,SEMIS,BODIES
from phone_proof import metrics
from plan import OUT,WORK,u

PAPER='#f4f5ef';INK='#193733';GREEN='#006354';RUST='#a84120';GREY='#4d6460'
@lru_cache(None)
def face(n,bold):
    fontdir=Path(os.environ.get('WINDIR',r'C:\Windows'))/'Fonts'
    return ImageFont.truetype(str(fontdir/('msyhbd.ttc' if bold else 'msyh.ttc')),n)

def sheet(w,h):
    out=Image.new('RGB',(w,h),PAPER)
    pen=ImageDraw.Draw(out)
    def text(x,y,t,n=20,color=INK,b=False):
        pen.text((x,y),t,font=face(n,b),fill=color,anchor='lm')
    return out,pen,text

def stop_proof(doc,p,parts):
    with (OUT/'stops.tsv').open(encoding='utf-8-sig') as fp:
        items=list(csv.DictReader(fp,delimiter='\t'))
    diffs=[r for r in items if r['same_shape']=='0']
    assert len(diffs)==12
    by={(r['page'],r['seq']):r for group in parts.values() for r in group if 101<=r['page']<=111 and r['sid'] not in SIGN_WIDTHS}
    target={}
    for r in sorted(by.values(),key=lambda r:(r['page'],r['seq'])):
        target.setdefault(r['sid'],r)
    assert len(by)==920 and len(target)==403
    ids=sorted(WIDTHS)
    assert len(ids)==63 and set(ids)<=set(target)
    scores=metrics(p,ids,minimum=.96)
    base={s:t for t,s in SEMIS.items()}
    with (OUT/'stop-forms.tsv').open('w',encoding='utf-8-sig',newline='') as fp:
        writer=csv.writer(fp,delimiter='\t',lineterminator='\n')
        writer.writerow('shape_id shape_code source input_code feature page seq width dice_500'.split())
        for s in sorted(set(ids)|set(SEMIS)|set(SEMIS.values())):
            row=p.rows[s];r=target[s]
            writer.writerow([s,u(row['cp']),row['source'],u(p.rows[base.get(s,s)]['cp']),
                'ss03=1' if s in base else '',r['page'],r['seq'],p.shapes[s]['width'],
                f'{scores[s]:.5f}' if s in scores else ''])
    print('Stop additions',len(ids),'minimum silhouette score',round(min(scores.values()),5))
    forms,pen,label=sheet(1540,1600)
    label(37,51,'塞音和塞擦音    /    主版新增的 63 个字形',34,INK,True)
    label(1267,51,'SimonCani   0.180',23,GREEN,True)
    label(38,111,'左侧是 PDF 原页，右侧是主测试版。下方为 PDF 页序、绘制序号和项目字形码。',21,GREY)
    label(1114,111,'橙点表示局部补画或改接笔画。',21,RUST)
    comp,line,text=sheet(1340,1690)
    text(37,52,'塞音和塞擦音    /    12 组图文差异',35,INK,True)
    text(1030,53,'§10.3 – §10.4    /    192 组',20,GREEN,True)
    text(38,111,'正文和配图各保留原印形。左栏的发音部位取自正文，按组内的原编号配对。另有 180 组主符号相同。',21,GREY)
    text(53,172,'正文小节与编号',19,GREY,True)
    text(423,172,'正文列表',19,GREEN,True)
    text(870,172,'发音器官图',19,RUST,True)
    for i,row in enumerate(diffs):
        y=197+i*112
        line.rectangle((36,y,1304,y+104),fill='white')
        text(53,y+29,'§'+row['section']+'     /     '+row['list_no'].zfill(2),18,GREY)
        explained=row['figure_matches']=='另写'
        text(203,y+29,'图与正文另写相同' if explained else '待复核',16,GREEN if explained else RUST,True)
        text(53,y+69,row['label'],20,INK,True)
        for x in (391,849):line.line((x,y+16,x,y+88),fill='#cfddd6')
    pics={}
    k=8;size=65
    npt=ImageFont.truetype(str(OUT/'SimonCani-NPT.otf'),size)
    for pg in range(101,112):
        page=doc[pg-1];bmp=page.render(scale=k,grayscale=True);im=bmp.to_pil()
        collect(pics,items,by,pg,im,k)
        def paste(out,x,baseline,r,n):
            s=r['sid']
            xx,yy=zip(*(v[-2:] for _,v in p.shapes[s]['ops']))
            l,h=(min(xx)-14)/1000,(max(xx)+14)/1000
            a,b=(min(yy)-16)/1000,(max(yy)+16)/1000
            y=page.get_height()-r['y'];em=r['em']
            clip=im.crop(tuple(round(t*k) for t in (r['x']+em*l,y-em*b,r['x']+em*h,y-em*a)))
            clip=clip.resize((round((h-l)*n),round((b-a)*n)),Image.Resampling.LANCZOS)
            out.paste(clip,(x-clip.width//2,baseline-round(n*b)))
        for i,s in enumerate(ids):
            r=target[s]
            if r['page']!=pg:continue
            x=36+(i%7)*211;y=158+(i//7)*151
            pen.rectangle((x,y,x+202,y+142),fill='white')
            label(x+13,y+16,'#'+str(s),16,GREY,True)
            if s not in BODIES:pen.ellipse((x+175,y+14,x+184,y+23),fill=RUST)
            label(x+13,y+126,f"{pg} / {r['seq']}",15,GREY)
            label(x+117,y+126,u(p.rows[s]['cp']),15,GREEN)
            pen.line((x+101,y+26,x+101,y+104),fill='#cfddd6')
            paste(forms,x+52,y+88,r,size)
            pen.text((x+153,y+88),chr(p.rows[s]['cp']),font=npt,fill=GREEN,anchor='ms')
        for i,row in enumerate(diffs):
            y=197+i*112
            for name,x,color in [('list',420,GREEN),('figure',870,RUST)]:
                if int(row[name+'_page'])!=pg:continue
                qs=row[name+'_seq'].split()
                ss=row[name+'_sid'].split()
                assert len(qs)==2
                for j,(q,s) in enumerate(zip(qs,ss,strict=True)):
                    r=by[pg,int(q)]
                    assert r['sid']==int(s)
                    paste(comp,x+37+j*76,y+69,r,68)
                text(x+176,y+30,row[name+'_no'].zfill(2)+'    /    #'+'   #'.join(ss),20,color,True)
                text(x+176,y+71,f"PDF {pg}    序号 "+'、'.join(qs),17,GREY)
        bmp.close();page.close()
    label(37,1556,'局部细节仍需复核。字形码供本项目试排，排印方法见 stop-forms.tsv。',19,GREY)
    forms.save(WORK/'stop-forms.png')
    index(items,pics,by,p)
    text(37,1581,'§10.3.1 正文 28 另列 #2231、#2232，与图 29 相同。图 28 的符号与正文 29 相同。',20,INK,True)
    text(37,1633,'§10.3.2 配图里这行的编号从左到右依次为 54、57、55、56。按图上的位置读，符号顺序与正文 54 至 57 一致。',19,GREY)
    comp.save(WORK/'stops.png')

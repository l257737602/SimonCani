"""Render an exact five-sample comparison with PDFium crops versus FreeType."""
from pathlib import Path
import io,base64,os
from PIL import Image,ImageFont,ImageDraw
from plan import Plan, OUT, WORK, read, u

def make():
    p=Plan();snips=read(WORK/'snippets.json')
    folder=Path(os.environ.get('WINDIR',r'C:\Windows'))/'Fonts'
    def f(n,bold=False):
        return ImageFont.truetype(str(folder/('msyhbd.ttc' if bold else 'msyh.ttc')),n)
    t=ImageFont.truetype(str(OUT/'SimonCani-NPT.otf'),60)
    im=Image.new('RGB',(1340,898),'#f6f6ef');d=ImageDraw.Draw(im)
    ink='#193733';green='#006354';rust='#a84120';grey='#4d6460'
    def text(x,y,s,font,color=ink,anchor='lm'):
        d.text((x,y),s,font=font,anchor=anchor,fill=color)
    text(48,60,'SimonCani    /    NPT 原页校样',f(36,True))
    text(1280,61,'五个来源   ·   主测试版 0.190',f(21),green,'rm')
    text(49,115,'红色三角指向原页上的目标。最右列由新字体实际渲染，私用码只供本版校对。',f(21),grey)
    for x,s in [(49,'PDF 原页与字体子集'),(487,'原页局部'),(796,'提取值'),(945,'字形编号'),(1086,'排印码'),(1230,'实排')]:
        text(x,174,s,f(20,True),grey,'lm' if x==49 else 'mm')
    for k,sid in enumerate([333,201,1122,1147,2960]):
        r=next(r for r in p.by[sid] if r['raw']==('é' if sid==333 else 'Ç'))
        cp=p.rows[sid]['cp'];y=207+k*120
        d.rectangle((36,y,1303,y+113),fill='white')
        text(51,y+32,('FIRST' if not r['doc'] else 'MAIN')+f"  第 {r['first']} 页",f(20,True))
        text(51,y+62,r['font'].split('+')[-1]+f"   0x{r['code']:02X}",f(17),grey)
        text(51,y+87,f"对象 {r['obj']}",f(16),grey)
        clip=Image.open(io.BytesIO(base64.b64decode(snips[r['uid']]))).convert('RGB')
        w=378;h=round(w/4)
        im.paste(clip.resize((w,h),Image.Resampling.LANCZOS),(487-w//2,y+10))
        d.polygon([(480,y+2),(494,y+2),(487,y+14)],fill=rust)
        d.polygon([(480,y+111),(494,y+111),(487,y+99)],fill=rust)
        text(796,y+50,r['raw'],f(38),rust,'mm')
        text(796,y+89,u(ord(r['raw'])),f(15),grey,'mm')
        text(945,y+57,'#'+str(sid),f(21),ink,'mm')
        text(1086,y+57,u(cp),f(20),green,'mm')
        d.line((1195,y+78,1265,y+78),fill='#b2cbbe')
        text(1230,y+78,chr(cp),t,green,'ms')
    text(49,850,'同一字节 0xC7 在两个 AbileBold 子集里也会变形。查原文时请同时记录文件、字体对象和字节。',f(20),grey)
    im.save(WORK/'examples.png')
if __name__=='__main__':make()

"""Native Word sample book for 0.190. Each green entry is a text run."""
import csv
from word_proof import (start,embed,table,line,specimen,element,Document,Inches,Pt,qn,
                        WORK,OUT,FONT,TTFont)
from print_map import NAMES,STYLES_BY_TAG

TARGET=WORK/'SimonCani-Scripts.docx'

def read(name):
    with (OUT/(name+'.tsv')).open(encoding='utf-8-sig') as fp:
        return list(csv.DictReader(fp,delimiter='\t'))

def location(r):
    return r['example_id'].replace('-',' / ')

def build():
    records=read('script-examples')
    locations={int(row['shape_id']):row for row in read('scope')}
    forms={int(row['shape_id']):row for row in read('print-forms')}
    assert len(records)==180 and len(forms)==434
    doc=start()
    doc.core_properties.title='SimonCani NPT 文字、例词与字形对照'
    sec=doc.sections[0]
    sec.left_margin=sec.right_margin=Inches(.8)
    sec.top_margin=sec.bottom_margin=Inches(.8)
    font=TTFont(FONT)
    cm=font.getBestCmap()
    used=[];all_samples=[]
    def page(num,name,source,lead):
        p=doc.add_paragraph()
        if num>1:p.paragraph_format.page_break_before=True
        p.paragraph_format.space_after=Pt(4)
        line(p,'SIMONCANI    /    NPT    '+font['name'].getDebugName(5).split()[-1]+
             f'                   {num:02d}   /   08                   '+source,10,True,'006354')
        p=doc.add_paragraph(style='Heading 1')
        p.paragraph_format.space_before=Pt(1)
        line(p,name,20,True)
        p=doc.add_paragraph()
        line(p,lead,11,False,'405D5D')
    def head(title):
        p=doc.add_paragraph()
        p.paragraph_format.keep_with_next=True
        p.paragraph_format.space_before=Pt(9)
        p.paragraph_format.space_after=Pt(5)
        line(p,title,12,True)
    def note(t):
        p=doc.add_paragraph()
        p.paragraph_format.space_before=Pt(8)
        p.paragraph_format.space_after=Pt(0)
        line(p,t,10.5,False,'455D5D')
    def grid(headers,widths,pad=4):
        assert abs(sum(widths)-6.9)<.01
        add=table(doc,headers,widths)
        def row():
            ps=add()
            for p in ps:
                p.paragraph_format.space_before=p.paragraph_format.space_after=Pt(pad)
            return ps
        return row
    def sample(p,text,size):
        assert all(ord(c) in cm for c in text),text
        specimen(p,text,size)
        all_samples.append(text)
    def show(p,r,size=20):
        rid=len(used)+1
        key=r['example_id']
        assert key not in used
        used.append(key)
        p._p.append(element('w:bookmarkStart',id=rid,name='NPT_'+key.replace('-','_')))
        sample(p,r['word_text'],size)
        p._p.append(element('w:bookmarkEnd',id=rid))
    def glyph(i):return chr(int(forms[i]['display_code'][2:],16))
    def compact(group,cols=3,size=19,pad=4,label='绘制序号与原字'):
        row=grid([label]*cols,[6.9/cols]*cols,pad)
        for j in range(0,len(group),cols):
            for p,r in zip(row(),group[j:j+cols]):
                line(p,r['paint_seq'].split()[0]+'    ',10,True,'526966')
                show(p,r,size)
    page(1,'复制出来的字符和纸面字样','前卷与主卷',
         '录入时优先用第四列的文字。若复制绿色样字，请选用 SimonCani NPT 字体。')
    head('同一处的三种表示')
    row=grid(['文件 / 页 / 序号','提取值','原字样','输入文字','原页线索'],[1.67,.83,.85,1.0,2.55],4)
    for i,where in [(139,'The 的前两个字母'),(148,'括号中的连接符'),(299,'With 的开头'),
                    (322,'Floréal 的开头'),(324,'Vitali 的开头'),(482,'HPr 后面的分号'),
                    (636,'SimonCani 的首字母'),(674,'小型大写 THE 的开头'),(794,'Füße 的第三个字母'),
                    (825,'official 中的连写'),(3156,'Sino-Tibetan 的后半部')]:
        a=locations[i]
        ps=row()
        line(ps[0],['FIRST','MAIN','22A','22B'][int(a['doc'])]+' / '+a['page']+' / '+a['seq'],10)
        line(ps[1],''.join(chr(int(c[2:],16)) for c in a['extracted_as'].split()),14,False,'9B421D')
        sample(ps[2],glyph(i),21)
        line(ps[3],forms[i]['text'],13,True)
        line(ps[4],where,10.5)
    head('输入时保留原来的字母')
    note('要复现 With 的开头，可输入 Wi，选中这两个字母并启用 ss15。其他位置的 © 仍须回原页核对。')
    note('本册另收 180 条原例。打开 scripts.html，按文件、页序和绘制序号查阅原页局部。')

    demo=[r for r in records if r['script']=='字体比较']
    page(2,'同样的字母，四种字形','FIRST 14、30',
         '原书第 2 章先在同一个词里混用四种字体，再用每种字体单独排印整组词。请比较每行的字母 o。')
    head('四个小写 o')
    row=grid(['原字体','序号','原字样','对应的样式集'],[1.75,1.0,1.45,2.7],5)
    for j,r in enumerate(demo[:4]):
        ps=row();line(ps[0],NAMES[j],12,True);line(ps[1],r['paint_seq'],11);show(ps[2],r,28)
        line(ps[3],r['features'],11)
    head('同一组词的混排与整组排印')
    row=grid(['排法','fall','dog','play','tomorrow'],[1.17,1.12,.95,1.31,2.35],8)
    for j,name in enumerate(['原书混排',*NAMES]):
        ps=row();line(ps[0],name,10.5,True)
        for p,r,w in zip(ps[1:],demo[4+j*4:8+j*4],['fall','dog','play','tomorrow'],strict=True):
            assert r['text']==w
            show(p,r,20)
    note('每个样式集只收本页例词用到的 12 个字母。输入其他字母时，字体会保留默认字形。')

    russian=[r for r in records if r['script']=='西里尔文']
    pending=[r for r in records if r['kind']=='待核']
    page(3,'西里尔字母与待核希腊文','FIRST、MAIN',
         '俄语斜体 т 容易误读为拉丁字母 m。两处 Петр 均保留原书的 е。')
    head('西里尔文的八处原例')
    row=grid(['文件 / 页 / 序号','原文输入','原字样','文字输入码位'],[1.55,1.05,1.35,2.95],4)
    for r in russian:
        ps=row();line(ps[0],location(r),10);line(ps[1],r['text'],12);show(ps[2],r,21)
        line(ps[3],r['text_codes'],9.5)
    head('§9.27   两处原文存疑')
    row=grid(['文件 / 页 / 序号','拉丁转写','纸面候选','按原页对形'],[1.8,1.65,1.6,1.85],7)
    for r in pending:
        ps=row();line(ps[0],location(r),10);line(ps[1],r['context'],12);line(ps[2],r['text'],14,False,'954421')
        show(ps[3],r,22)
    note('这两处的希腊语拼法仍存疑。候选只记录可见字形，录入时请保留旁边的拉丁转写。')

    early=[r for r in records if r['script']=='希腊文' and r['kind']!='待核'
           and (r['doc']!='2' or int(r['page'])<19)]
    page(4,'希腊文的例词与字母','FIRST、MAIN、22A',
         '字母与音标共用码位时，可选中例词，按校对页的标注启用 ss09 或 ss10。')
    for part,name in [(early[:6],'前卷 FIRST'),(early[6:],'主卷 MAIN 与第 22 章开头')]:
        head(name)
        row=grid(['页 / 序号','文字','原字样']*2,[.95,1.1,1.4]*2,6)
        for j in range(0,len(part),2):
            ps=row()
            for k,r in enumerate(part[j:j+2]):
                loc=('22A ' if r['doc']=='2' else '')+r['page']+' / '+r['paint_seq'].split()[0]
                line(ps[k*3],loc,10);line(ps[k*3+1],r['text'],12);show(ps[k*3+2],r,19)
    note('本页保留原书的重音与气符。请勿按拉丁转写补加附标，或用近音的音标替换字母。')

    def on(n):return [r for r in records if r['doc']=='2' and int(r['page'])==n]
    p20=on(20)
    page(5,'古希腊文字母表与独立附标','22A 19–20',
         '下表按绘制序号排列，数字是原页定位信息。单独列出的气符和重音记号保留在自己的位置，避免它们误附在前一个字母上。')
    head('第 19 页   单列的三种符号')
    compact(on(19),3,22,6)
    head('第 20 页   字母、字母组及附标')
    compact(p20[:44],4,22,4)
    note('序号 160 对照普通 σ 和词尾 ς。序号 358 的短横表示后面还有字母。两处短横都保留。')

    page(6,'多层附标与元音组合','22A 20',
         '短竖笔出现在元音下方时，需先分清下标 ι 和音标的成音节附标。这里保留希腊文的下标写法。')
    head('元音与双元音')
    compact(p20[44:63],4,21,4)
    head('气符、曲折号、分音符与下标')
    compact(p20[63:],3,20,5)
    note('序号 1517 和 1518 合成 Ἆ，1519 是独立的 ι。另请比较 1543 和 1547 的附标位置。')

    page(7,'重音位置与跨行拼接','22A 21–22',
         '第 21 页的 βιός 和 βίος 重音不同。序号 659 的例词跨两行，合并后仍保留两个 γ。')
    head('第 21 页   音节与词例')
    compact(on(21),3,20,5)
    head('第 22 页   字母与字母组')
    compact(on(22),3,20,5)
    note('δίφθογγος 保留序号 664、666 的两个 γ，去掉 665 的断行短横。校对页可查看原书的两行。')

    page(8,'正文连写与标题字样','样式集 ss15–ss20',
         '输入普通字母后，按左栏给相应的字母或短语设置样式集。也可以直接复制绿色样字。')
    head('正文与标题的样式')
    row=grid(['样式集','排印示例','用法'],[1.0,3.91,1.99],8)
    for tag,example,usage in [
         ('ss15','Th   Wh   Wi   Vi   Fi   Fl   Ti','正文连写'),
         ('ss16','Th   Wh   Fi   Ti   fi   fl   ff   ffi','斜体连写'),
         ('ss17','NATURAL PHONETICS','小型大写'),
         ('ss18','Contents','粗体标题'),
         ('ss19','Natural Phonetics & Tonetics','书名'),
         ('ss20','Atlante Linguistico Italiano','标题斜体')]:
        left=example;direct=''
        mapping={v:k for k,v in STYLES_BY_TAG[tag].items()}
        while left:
            if left.startswith(' '):direct+=' ';left=left[1:];continue
            key=next(k for k in sorted(mapping,key=len,reverse=True) if left.startswith(k))
            direct+=glyph(mapping[key]);left=left[len(key):]
        ps=row();line(ps[0],tag,11,True)
        sample(ps[1],direct,17 if tag in ('ss19','ss20') else 19)
        line(ps[2],usage,10.5)
    head('保留单独字形的情况')
    row=grid(['原页用途','字样','输入方法'],[1.57,1.72,3.61],7)
    for title,ids,note_text in [
        ('IPA 缩写',[966,967,968],'正文保留字母 I、P、A。'),
        ('三种连接符',[148,291,1429],'三处文字都是 &，字形有区别。'),
        ('花饰',[1587],'只作版面装饰，不赋予读音。')]:
        ps=row();line(ps[0],title,11)
        sample(ps[1],(' ' if len(ids)>1 and ids[0]==148 else '').join(map(glyph,ids)),23)
        line(ps[2],note_text,10.5)
    note('封面另有 88 种字样。录入时保留原文，选用 Arial 的常规、粗体、斜体或粗斜体。')
    assert len(used)==len(records)==180
    embed(doc,TARGET)
    checked=Document(TARGET)
    runs=checked._element.xpath('.//w:r[w:rPr/w:rFonts[@w:ascii="SimonCani NPT"]]')
    assert [r.text for r in runs]==all_samples
    assert not checked.inline_shapes
    bookmarks=checked._element.xpath('.//w:bookmarkStart')
    assert len(bookmarks)==180
    for mark,item in zip(bookmarks,used,strict=True):
        assert mark.get(qn('w:name'))=='NPT_'+item.replace('-','_')
        assert mark.getnext().text==next(r['word_text'] for r in records if r['example_id']==item)
    print(TARGET.name,len(runs),'live examples and',len(used),'bookmarks')

if __name__=='__main__':build()

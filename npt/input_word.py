"""Editable concordance of the 244 reviewed examples. No pictures or field codes."""
import csv
from itertools import zip_longest
from word_proof import (start,embed,specimen,table,line,element,WORK,OUT,FONT,NAME,
                        Document,TTFont,Inches,Pt,qn)
from input_plan import SELECTED,UPPER,CONTOURS

FILE=WORK/'SimonCani-Inputs.docx'
GREEN='006354'
SLATE='415F60'
UMBER='954421'
WIDTH=6.9

def build():
    doc=start()
    doc.core_properties.title='SimonCani NPT · 244 条可编辑的原书例组'
    section=doc.sections[0]
    section.left_margin=section.right_margin=Inches(.8)
    section.top_margin=section.bottom_margin=Inches(.78)
    font=TTFont(FONT)
    version=font['name'].getDebugName(5).split(' ')[-1]
    with (OUT/'input-review.tsv').open(encoding='utf-8-sig') as fp:
        items={int(r['reading_id']):r for r in csv.DictReader(fp,delimiter='\t')}
    assert items.keys()==SELECTED
    order=[]
    def page(n,title,ref,lead):
        p=doc.add_paragraph()
        if n>1:p.paragraph_format.page_break_before=True
        p.paragraph_format.space_after=Pt(5)
        line(p,f'SIMONCANI   /   NPT    {version}                       {n:02d}   /   11                  {ref}',10,True,GREEN)
        p=doc.add_paragraph(style='Heading 1')
        p.paragraph_format.space_before=Pt(1)
        p.paragraph_format.space_after=Pt(6)
        line(p,title,20,True)
        p=doc.add_paragraph()
        p.paragraph_format.space_after=Pt(11)
        line(p,lead,11,False,SLATE)
    def heading(text):
        p=doc.add_paragraph()
        p.paragraph_format.space_before=Pt(10)
        p.paragraph_format.space_after=Pt(5)
        p.paragraph_format.keep_with_next=True
        line(p,text,12,True)
    def note(text):
        p=doc.add_paragraph()
        p.paragraph_format.space_before=Pt(9)
        p.paragraph_format.space_after=Pt(0)
        line(p,text,10.5,False,SLATE)
    def grid(header,widths,pad=4):
        assert abs(sum(widths)-WIDTH)<.01
        add=table(doc,header,widths)
        def row():
            ps=add()
            for p in ps:
                p.paragraph_format.space_before=Pt(pad)
                p.paragraph_format.space_after=Pt(pad)
            return ps
        return row
    def sample(p,i,size=20):
        assert i not in order
        r=items[i]
        order.append(i)
        p._p.append(element('w:bookmarkStart',id=i,name=f'NPT_{i}'))
        specimen(p,r['word_text'],size)
        if 'ːː' in r['word_text']:
            p.runs[-1]._r.rPr.insert_element_before(element('w:kern',val=2),'w:sz','w:szCs')
        p._p.append(element('w:bookmarkEnd',id=i))
    def number(p,i):
        line(p,str(i),10,True,SLATE)
    def words(a,b,pad=4,size=18):
        row=grid(['记录与例词','可复制转写','记录与例词','可复制转写'],[1.6,1.85,1.6,1.85],pad)
        for pair in zip_longest(a,b):
            ps=row()
            for j,i in enumerate(pair):
                if not i:continue
                label=items[i]['label'].replace('西班牙语 · ','西 · ').replace('意大利语 · ','意 · ')
                label=label.replace('边音对照 · 2/2','边音对照')
                number(ps[2*j],i)
                line(ps[2*j],'  '+label,10.5)
                sample(ps[2*j+1],i,size if i!=2910 else 15)
    def choose(*refs):
        return sorted(i for i in items if items[i]['reference'] in refs)

    page(1,'调符的方向与间距','图 7.1    /    §7.28      ·      PDF 2、20',
         '本册收录 244 条校样。绿色字样均可复制，粘贴后请保留 SimonCani NPT 字体。在 inputs.html 中查记录号可核对原页。需要改动个别附标时，可在该页复制分解输入。')
    heading('图表与正文中的五种调符')
    row=grid(['走向','图中记录','图 7.1','正文记录','§7.28','两处比较'],[.85,.85,.85,.85,.85,2.65],5)
    for j,name in enumerate(['升','降','高升','低升','升降']):
        a,b=267+2*j,292+3*j
        ps=row()
        line(ps[0],name,11,True)
        number(ps[1],a);sample(ps[2],a,24)
        number(ps[3],b);sample(ps[4],b,24)
        line(ps[5],['正文竖线略靠左','正文竖线略靠右','正文竖线略靠右','同形，文字说明有分歧','图中两段的间距较窄'][j],10.5)
    heading('§7.28   额外组合中的十条调线')
    row=grid(['记录','从左向右','原形','记录','从左向右','原形'],[.73,1.55,1.17]*2,5)
    for j in range(5):
        ps=row()
        for offset,i in [(0,319+2*j),(3,320+2*j)]:
            number(ps[offset],i)
            line(ps[1+offset],CONTOURS[i-319],11)
            sample(ps[2+offset],i,23)
    note('第四项在图中标为 Low falling，正文为 low rising。两处共用字形。“平、升、降”仅说明线条走向。')

    page(2,'表格里的省略与位置','图 7.3    /    §8.11      ·      PDF 14、44',
         '同一行中，省略号占据自己的位置。下表各项保留原来的字形差异。九个方格各表示一个位置，可直接排在文字中。')
    heading('图 7.3 下表   五处省略与九处对照')
    row=grid(['记录','所在格','原形','记录','所在格','原形'],[.65,1.92,.88]*2,4)
    for left,right in zip([637,638,640,639,641,643,644],[664,666,667,668,669,670,686]):
        ps=row()
        for off,i in [(0,left),(3,right)]:
            number(ps[off],i);line(ps[off+1],items[i]['label'],10.5);sample(ps[off+2],i,21)
    heading('§8.11   叉号在格内的九种位置')
    row=grid(['左列','中列','右列'],[2.3]*3,7)
    for triple in [(1539,1535,1542),(1537,1534,1538),(1541,1536,1540)]:
        for p,i in zip(row(),triple):
            number(p,i);line(p,'    '+items[i]['label'].split(' · ')[-1]+'      ',11);sample(p,i,26)
    note('九格按实际位置重排。原书先列中央，再列上、下、左、右及四角。叉号和外框在这里共用一个项目字形。')

    page(3,'长塞擦音与分写反例','§9.15–16      ·      PDF 79–80',
         '先看完整符号和专用塞音的区别，再对照原书列出的分写反例。')
    def pairs(title,a,b,head):
        heading(title)
        row=grid(['记录',head[0],'记录',head[1]],[.8,2.65,.8,2.65],3)
        for left,right in zip(a,b,strict=True):
            ps=row()
            number(ps[0],left);sample(ps[1],left,17)
            number(ps[2],right);sample(ps[3],right,17)
    pairs('§9.15   同一组的两种写法',range(2264,2272),range(2272,2280),['完整符号重复','专用塞音在前'])
    pairs('§9.16   普通塞音与后续音段',range(2282,2284),range(2284,2286),['后接完整塞擦音','后接独立擦音'])
    pairs('§9.16   两组分写反例',range(2328,2336),range(2336,2344),['第 1 组','第 2 组'])

    page(4,'鼻音与塞音例词','§9.25–26      ·      PDF 85–86',
         '利用例词可以检索原文。转写保留原书的音标、长度和重音，多个读法之间用逗号或分号分隔。')
    for ref,title in [('§9.25','§9.25   鼻音'),('§9.26','§9.26   塞音')]:
        heading(title)
        row=grid(['记录','例词','可复制转写'],[.8,2.05,4.05],3)
        for i in choose(ref):
            ps=row()
            number(ps[0],i);line(ps[1],items[i]['label'],11);sample(ps[2],i,19)
    note('2776 同时收录 inferior 的两种读法和 emphasis 的例子。2782 保留了 song 的两个读法。')

    page(5,'擦音及其邻近音段','§9.27–29      ·      PDF 86–87',
         '先对照 dilution 与 delusion 的两种读法。2842 的原页在词中换行。这里已经合成一行，省写用的短横仍保留在 2841 和 2910 中。')
    a=choose('§9.27')
    heading('§9.27   英语与其他语言的例词')
    words(a[:9],a[9:],4,18)
    heading('§9.28–29   近音与边擦音等例词')
    b=choose('§9.28','§9.29')
    words(b[:4],b[4:],4,18)
    note('检索 dilution，可在校对页对照原来的两行、按坐标复排的字样和去掉断行短横的连续输入。')

    page(6,'轻击、颤音与边音','§9.30–31      ·      PDF 88',
         '记录 2959 与 2960 都写作 carro。先看较长的音段出现在轻击之前还是之后，再用 2961 与 2962 单独比较两个片段。')
    heading('§9.30   近音、颤音与轻击')
    a=choose('§9.30')
    words(a[:10],a[10:],4,19)
    heading('§9.31   边音')
    a=choose('§9.31')
    words(a[:3],a[3:],4,19)
    note('括号内的地名或语种用于区别同一拼写下的例子。书中两个 red 的起首音标各有自己的输入，另一种写法不会替换它。')

    page(7,'从发音练习到词语对照','§9.32–33      ·      PDF 89–90',
         '两个长音符之间留有细缝，可分别编辑。注意第 3006 条到第 3007 条由元音到近音的变化。')
    heading('§9.32   练习与对照')
    a=choose('§9.32')
    words(a[:9],a[9:],2,17)
    heading('§9.33   比较边音与其他音段')
    a=choose('§9.33')
    words(a[:8],a[8:],2,17)

    for page_no,first_id,title,pdf in [(8,6825,'不圆唇元音的叠印',140),(9,6885,'圆唇元音的叠印',141)]:
        ref='10.9.'+str(page_no+7)
        page(page_no,title,f'图 {ref}      ·      PDF {pdf}',
             '每行对应原图右端的两种叠印。绿色字样可作为一个字符复制。若需分开编辑，请查同号的分解输入，并仅对这一组启用 ss06。')
        heading('先辨认底字，再核对三角、双点与短音符的位置')
        row=grid(['行','底字码','记录','清音','记录','浊音','双点位置'],[.48,1.2,.7,1.02,.7,1.02,1.78],8)
        for j in range(10):
            i=first_id+j*6
            ps=row()
            line(ps[0],str(j+1),10)
            line(ps[1],items[i]['input_codes'].split()[0],10)
            number(ps[2],i);sample(ps[3],i,28)
            number(ps[4],i+1);sample(ps[5],i+1,28)
            upper=i+1 in UPPER
            line(ps[6],'上方，短音符之下' if upper else '底字下方',10.5,upper,UMBER if upper else SLATE)
        note('清音一列在底字下方放空心三角，项目部件为 U+F02F3。浊音一列的下双点用 U+0324，上双点用 U+0308。两列都在最后加短音符 U+0306。')
        note('第 1 行保留 i 的点。第 3 行的倒置字母下方已有笔画，6838 的双点放在上方。' if page_no==8 else
             '第 3 行和第 7 行的双点位于上方，分别对应 6898 与 6922。两个例子都保留双点上方的短音符。')

    page(10,'送气对照与成音节喉音','§10.9.17、§10.9.20      ·      PDF 143–144',
         '普通话例组要连同重音符号一起看。下表中的九种喉音各有一条下竖线，位置随底字变化。')
    heading('§10.9.17   普通话的八个例子')
    row=grid(['记录','送气组及对照','记录','非送气组及对照'],[.83,2.62,.83,2.62],4)
    for a,b in [(7025,7028),(7026,7029),(7027,7030),(7031,7032)]:
        ps=row()
        number(ps[0],a);sample(ps[1],a,21);number(ps[2],b);sample(ps[3],b,21)
    heading('§10.9.20   下竖线与底字的相对位置')
    row=grid(['记录','原例','可复制字形','分解输入，启用 ss06'],[.83,1.6,1.45,3.02],5)
    for i in choose('§10.9.20'):
        ps=row()
        number(ps[0],i);line(ps[1],items[i]['label'],10.5);sample(ps[2],i,22)
        line(ps[3],items[i]['input_codes'],10)
    note('原图中的下竖线比底字字号大 15%。按原例调整后的合成字形已经包括这一差别。')

    page(11,'下标、缩小字母和留白','PDF 148、166、178、188、220',
         '协同发音的下标可以单独选择。后六个缩小字母可直接复制，也可在普通字母上启用 ss08。最后一项保留了正常音域例图中的空白。')
    for title,group in [('图 11.1   协同发音',[7201,7203]),('§11.22   缩短的类别符号',[7368,7384]),
                         ('图 12.2 和图 12.6   相同字样的两种用途',[7757,7758,7769,7770]),
                         ('图 14.1   正常音域',[8037])]:
        heading(title)
        row=grid(['记录','原图位置','字样','排法'],[.8,1.95,1.1,3.05],4)
        for i in group:
            ps=row()
            number(ps[0],i);line(ps[1],items[i]['label'],10.5);sample(ps[2],i,24)
            text=('p 加下标 a，U+2090' if i==7201 else 'p 加下标 l，U+2097' if i==7203 else
                  '缩至 75%，抬高 0.190 em' if i<7700 else '缩至 80%，抬高 0.259 em' if i<8000 else
                  '两侧之间留出 0.150 em')
            line(ps[3],text,10.5)
    note('原页检索可用记录号、字形号或小节。附标和私用字形在其他字体中可能缺失。校对时，请核对字体名称及版本。')
    assert set(order)==SELECTED and len(order)==244
    embed(doc,FILE)
    verify(order,items)
    print(FILE.name,len(order),'bookmarked live samples, complete embedded font')

def verify(order,items):
    checked=Document(FILE)
    runs=checked._element.xpath('.//w:r[w:rPr/w:rFonts[@w:ascii="SimonCani NPT"]]')
    assert len(runs)==len(order) and not checked.inline_shapes
    for run,i in zip(runs,order,strict=True):
        assert run.getprevious().get(qn('w:name'))==f'NPT_{i}'
        assert run.getnext().get(qn('w:id'))==str(i)
        assert run.text==items[i]['word_text'],(i,run.text)
        assert all(run.rPr.rFonts.get(qn('w:'+key))==NAME for key in ['ascii','hAnsi','eastAsia','cs'])
        assert (run.rPr.find(qn('w:kern')) is not None)==('ːː' in run.text)
        assert run.rPr.find(qn('w14:ligatures')).get(qn('w14:val'))=='none'

if __name__=='__main__':
    build()

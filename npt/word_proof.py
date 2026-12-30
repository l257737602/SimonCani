"""Build the editable Word test. The embedded font is for local checking only."""
from io import BytesIO
from pathlib import Path
from uuid import UUID
from zipfile import ZipFile, ZIP_DEFLATED
from lxml import etree as ET
from docx import Document
from docx.shared import Pt, Inches, RGBColor
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from fontTools.ttLib import TTFont

OUT=Path(__file__).resolve().parent
WORK=OUT/'work'
FONT=OUT/'SimonCani-NPT.otf'
TARGET=WORK/'SimonCani-Word.docx'
NAME='SimonCani NPT'


def element(tag,**attrs):
    node=OxmlElement(tag)
    for key,value in attrs.items():
        node.set(qn(tag.split(':')[0]+':'+key),str(value))
    return node


def embed(doc,target=TARGET,font_path=FONT,family_name=NAME):
    data=BytesIO()
    doc.save(data)
    with ZipFile(data) as z:
        entries={n:z.read(n) for n in z.namelist()}
    table=ET.fromstring(entries['word/fontTable.xml'])
    assert not any(n.get(qn('w:name'))==family_name for n in table)
    family=element('w:font',name=family_name)
    family.append(element('w:charset',val='00'))
    family.append(element('w:family',val='roman'))
    family.append(element('w:pitch',val='variable'))
    font=bytearray(font_path.read_bytes())
    key=UUID('9F1C7947-B7DF-4F96-B8C1-498B710F10AF')
    mask=key.bytes[::-1]
    for j in range(32):
        font[j]^=mask[j%16]
    tag=element('w:embedRegular',fontKey='{'+str(key).upper()+'}',subsetted='false')
    tag.set(qn('r:id'),'rId1')
    family.append(tag)
    table.append(family)
    entries['word/fonts/font1.odttf']=bytes(font)
    rels=ET.Element('Relationships',nsmap={None:'http://schemas.openxmlformats.org/package/2006/relationships'})
    ET.SubElement(rels,'Relationship',Id='rId1',Type='http://schemas.openxmlformats.org/officeDocument/2006/relationships/font',Target='fonts/font1.odttf')
    types=ET.fromstring(entries['[Content_Types].xml'])
    types.insert(0,ET.Element('{'+types.nsmap[None]+'}Default',Extension='odttf',
        ContentType='application/vnd.openxmlformats-officedocument.obfuscatedFont'))
    for name,root in [('word/fontTable.xml',table),('word/_rels/fontTable.xml.rels',rels),('[Content_Types].xml',types)]:
        entries[name]=ET.tostring(root,encoding='UTF-8',xml_declaration=True,standalone=True)
    with ZipFile(target,'w',ZIP_DEFLATED) as z:
        for n,b in entries.items():z.writestr(n,b)
    assert Document(target).core_properties.title==doc.core_properties.title
    with ZipFile(target) as z:
        assert z.testzip() is None
        embedded=bytearray(z.read('word/fonts/font1.odttf'))
        for i in range(32):
            embedded[i]^=mask[i%16]
        assert bytes(embedded)==font_path.read_bytes()


def specimen(p,text,size=19,ligatures='none'):
    run=p.add_run(text)
    run.font.name=NAME
    run.font.size=Pt(size)
    run.font.color.rgb=RGBColor.from_string('006354')
    props=run._r.get_or_add_rPr()
    for key in ('eastAsia','cs'):
        props.rFonts.set(qn('w:'+key),NAME)
    props.insert(1,element('w:noProof'))
    props.append(element('w14:ligatures',val=ligatures))


def start():
    doc=Document()
    doc.core_properties.title='SimonCani NPT 字形与输入校样'
    doc.core_properties.author='SimonCani NPT'
    doc.core_properties.comments=''
    section=doc.sections[0]
    section.page_width=Inches(8.5)
    section.page_height=Inches(11)
    section.left_margin=section.right_margin=section.top_margin=section.bottom_margin=Inches(1)
    settings=doc.settings.element
    for entry in settings.xpath('./w:compat/w:compatSetting'):
        if entry.get(qn('w:name'))=='compatibilityMode':
            entry.set(qn('w:val'),'15')
    settings.insert_element_before(element('w:embedTrueTypeFonts'),'w:proofState','w:defaultTabStop','w:compat')
    for name,sz in [('Normal',12),('Heading 1',15),('Title',18)]:
        st=doc.styles[name]
        st.font.name='Times New Roman'
        st.font.size=Pt(sz)
        st.font.bold=name!='Normal'
        st.font.color.rgb=RGBColor(0,0,0)
        fonts=st.element.get_or_add_rPr().rFonts
        for attr in list(fonts.attrib):
            if 'theme' in attr.lower():del fonts.attrib[attr]
        fonts.set(qn('w:eastAsia'),'Microsoft YaHei')
        st.paragraph_format.space_after=Pt(6)
        st.paragraph_format.space_before=Pt(12 if name=='Heading 1' else 0)
        st.paragraph_format.line_spacing=1.1
        for border in st.element.xpath('./w:pPr/w:pBdr'):
            border.getparent().remove(border)
    return doc


def forms(*ids):
    return ''.join(chr(0xf0000+s) for s in ids)


def line(p,txt,size=11,bold=False,color='1F3736'):
    run=p.add_run(txt)
    run.font.size=Pt(size)
    run.font.bold=bold
    run.font.color.rgb=RGBColor.from_string(color)


def table(doc,labels,widths):
    t=doc.add_table(rows=0,cols=len(widths))
    t.autofit=False
    for col,w in zip(t.columns,widths):
        col.width=Inches(w)
    borders=element('w:tblBorders')
    for side in ['top','bottom','insideH','insideV','left','right']:
        borders.append(element('w:'+side,val='single',sz='4',color='D6DFDE'))
    t._tbl.tblPr.insert_element_before(borders,'w:tblLayout','w:tblLook')
    def add():
        row=t.add_row()
        row._tr.get_or_add_trPr().append(element('w:cantSplit'))
        ps=[]
        for cell,w in zip(row.cells,widths,strict=True):
            cell.width=Inches(w)
            cell.vertical_alignment=WD_CELL_VERTICAL_ALIGNMENT.CENTER
            p=cell.paragraphs[0]
            p.paragraph_format.line_spacing=1.0
            p.paragraph_format.space_before=Pt(4)
            p.paragraph_format.space_after=Pt(4)
            ps.append(p)
        return ps
    headers=add()
    t.rows[0]._tr.get_or_add_trPr().append(element('w:tblHeader'))
    for cell,p,txt in zip(t.rows[0].cells,headers,labels,strict=True):
        cell._tc.get_or_add_tcPr().insert_element_before(element('w:shd',fill='E5EFEE'),'w:vAlign')
        p.paragraph_format.keep_with_next=True
        line(p,txt,10,True)
    return add


def build():
    import csv
    doc=start()
    font=TTFont(FONT)
    version=font['name'].getDebugName(5).split(' ')[-1]
    assert NAME==font['name'].getDebugName(1)
    with (OUT/'phonic-forms.tsv').open(encoding='utf-8-sig') as fp:
        required={int(r['shape_id']) for r in csv.DictReader(fp,delimiter='\t')}
    doc.add_paragraph('SimonCani NPT 字形与输入校样','Title')
    doc.add_paragraph(f'文档内嵌 SimonCani NPT {version}，绿色样字可以直接复制。\n若看到方框或空白，请确认排版软件是否载入了字体。')
    doc.add_paragraph('章号的三种排法','Heading 1')
    add=table(doc,['普通输入','启用可选连字','原形码 U+F014D'],[2.0,2.25,2.25])
    p,q,r=add()
    specimen(p,'Ch',21)
    specimen(q,'Ch',21,'all')
    specimen(r,forms(333),21)
    p=doc.add_paragraph()
    p.paragraph_format.space_before=Pt(5)
    line(p,'前两格都保存字母 C 和 h。若中格与右格同形，说明可选连字生效。若中格仍分写，正文可保留 Ch，校对字形时看右格。',11)
    doc.add_paragraph('附标与新增字形','Heading 1')
    add=table(doc,['核对项目','可编辑样字','检查要点'],[1.22,2.48,2.80])
    used=[]
    def row(label,items,note,sz=18,gap='  '):
        a,b,c=add()
        b.paragraph_format.space_before=Pt(6)
        b.paragraph_format.space_after=Pt(8 if label=='叠加附标' else 6)
        line(a,label,10.5,True)
        if isinstance(items,str):
            specimen(b,items,sz,'standard')
        else:
            used.extend(items)
            specimen(b,gap.join(forms(i) for i in items),sz)
        line(c,note,10)
    row('叠加附标','ɑ̃̇    n̥    ɑ̥̩    t͡ʃ','上点高于波纹，下竖线低于圆圈。')
    row('格内中央','e\u0323    a\u0323    i\u0323    \u1e8f','§8.11 末例 y 用上点，前三例用下点。')
    row('斜体元音',[2779,2845,2781,2782],'双点上分别有斜线和横线。')
    row('圈与下点',[2784,2799,2838,2929],'圆圈、实点、空三角应清晰可辨。')
    row('类别符号',[1577,2877,2881,3079],'下方依次为横、竖、竖、叉。')
    row('辅音移位',[2871,2872,2873,2874],'前移、后移、较紧、较松。')
    row('位置变体',[2936,2937,403,404],'右尖号高度不同。末两形为一对。')
    row('发音调节',[3083,3084,3085,3088,3095,3096],'注意斜杠、四枚三角和六瓣星号。',16)
    row('去鼻化',[3089,3090,3091],'三形的横画都应贯穿字身。')
    row('波线图格',[725,2790,718,2791,2792,2793,2794,717,2803,2812],'相邻格共用边线，末格较高。',22,'')
    row('点阵图格',list(range(3062,3073)),'混合发声的点列位置不同。',22,'')
    assert set(used)==required and len(used)==50
    note=doc.add_paragraph()
    note.paragraph_format.space_before=Pt(7)
    line(note,'原页见 Natural Phonetics & Tonetics 主卷第 8、11–14 章。后四章的 50 个字形使用项目临时码，可查阅 phonic-forms.tsv。',10,False,'465B5A')
    # The second sheet is a complete, copyable type specimen of the old
    # study-only inventory. None of the symbols are screenshots.
    title=doc.add_paragraph('补入主版的 93 个校样字形','Title')
    title.paragraph_format.page_break_before=True
    doc.add_paragraph('绿色样字沿用原校样的临时码。复制到正文时请保留 SimonCani NPT 字体。')
    doc.add_paragraph('第 8 章的过渡元音、唇形与音色','Heading 1')
    add=table(doc,['原页位置','可编辑样字','检查要点'],[1.32,2.65,2.53])
    used.clear()
    row('图 8.12',[1533,1537,1539,1540,1542,1543,1544,1545,1547,1548],'第二形的内竖线与下缘相接。',20,' ')
    row('图 8.12',[1549,1550,1551,1552,1553,1555,1556,1557,1558,1559],'首形与上行第六形的斜线反向。',18,' ')
    row('图 8.12',[1560,1561,1562,1563,1564,1565,1566,1567],'首形有内竖线，第五形有底横。',20,' ')
    row('图 8.15 下排',[1588,1589,1590,1591,1592,1593,1594,1595,1596,1597,1599],'第四形长横在上，第五形在下。',18,' ')
    row('唇形对比',[1579,1580,1581,1582,1584,1585,1586],'比较下方的短横和弧线。',20,' ')
    row('图 8.18、8.19',[1620,1621],'首形左侧有高钩，次形带斜线。')
    doc.add_paragraph('附标、字母、图例与数字','Heading 1')
    add=table(doc,['原页位置','可编辑样字','检查要点'],[1.32,2.65,2.53])
    row('第 7 章',[1025,1026,1074,1078,1079,1155,1156,1164],'留意下钩、贯穿横画和长短尾。',20,' ')
    row('图 7.3 下表',[1046,1055,1056,1057,1062,1064],'每个符号单独保留图中的写法。')
    row('§7.30',[1150,1151,1152,1153,1154],'末形双点上方还有三层附标。',19)
    row('第 8 章',[1443,*range(1444,1454)],'先看衬线 1，再看等宽的 0 到 9。',20,' ')
    row('语言实例',[695,1006,1468,1469,1503,1505,1522,3151],'倒数第二形下方有实点。',20,' ')
    row('其他原页',[441,442,742,821,822,823,3157],'曲线先降后升，末形为低位直角。',20,' ')
    with (OUT/'finished-forms.tsv').open(encoding='utf-8-sig') as fp:
        batch={int(r['shape_id']) for r in csv.DictReader(fp,delimiter='\t')}
    assert len(used)==len(batch)==93 and set(used)==batch
    extra=doc.add_paragraph()
    extra.paragraph_format.space_before=Pt(9)
    line(extra,'章号范围　',11,True)
    specimen(extra,'16-21    16–21',17)
    line(extra,'　右例见第 22 章第一份 PDF 第 2 页，使用 U+2013。',10)
    assert all(ord(c) in font.getBestCmap() for c in '16-21    16–21')
    note=doc.add_paragraph()
    note.paragraph_format.space_before=Pt(7)
    line(note,'图 8.15 下排的首个样字、§7.30 的首个叠写元音和末行的下降曲线，提取后都可能变成 í。请在 finished.html 中按字体对象和页序核对。',10,False,'465B5A')
    title=doc.add_paragraph('斜体对照、附标和发声图格','Title')
    title.paragraph_format.page_break_before=True
    doc.add_paragraph('本页按原书的字样分组。绿色为可编辑文字，示例中的空格仅用于分隔。')
    doc.add_paragraph('提取值与实际输入','Heading 1')
    add=table(doc,['原页或输入','可编辑样字','检查要点'],[1.32,2.65,2.53])
    row('前卷第 8 页','Saíu    Floréal','首例提取为 ì，实印 í。',17)
    row('重音与分音','í  é  è  á  ï  à  ä  É','八个字母均使用标准码位。')
    row('普通分写','fi   fl   ff   ffi   ffl','保留每个字母。默认不合并成连字。',17)
    row('§7.39 连写','ﬁ    ﬂ    ﬀ    ﬃ    ﬄ','五个兼容字符，用于展示反例。',17)
    doc.add_paragraph('§7.32 的斜体与其他字母变体','Heading 1')
    add=table(doc,['对照位置','可编辑样字','检查要点'],[1.32,2.65,2.53])
    used160=used[:]
    used.clear()
    row('斜体小写','abcdefghijklm','保留字母文本，设置 ss04。',16)
    row('斜体小写','nopqrstuvwxyz','若上两组为正体，请看下行。',16)
    for record in doc.tables[-1].rows[1:]:
        run=record.cells[1].paragraphs[0].runs[-1]
        sets=element('w14:stylisticSets')
        sets.append(element('w14:stylisticSet',id=4,val=1))
        run._r.get_or_add_rPr().append(sets)
    row('直接对形',[205,233,211,99,97,304,98,236,235,232],'本行用原形码，比较斜体写法。',18,' ')
    row('表 24-002',[203,640,1229,1230,578,1008,487,580],'比较斜线、下钩和下方双点。',20,' ')
    row('多层附标',[1154,1150,1349,1353,1352],'书页 104 第三栏末行，分列示形。',18,'  ')
    row('豪萨语例词',[2821,2822,2823],'末形右上方的钩伸出字身。',19,'    ')
    row('独立附标',[815,816,817,819],'斜线、横线和折线均保留独立字宽。',19,'    ')
    row('希腊文附标',[3121,3122,3123,3125,3126,3134],'前两个气符开口方向不同。',19,'   ')
    doc.add_paragraph('前卷图 4.4 的小图格','Heading 1')
    add=table(doc,['图中标号','可编辑样字','检查要点'],[1.32,2.65,2.53])
    row('B 至 F+',[717,725,726,718,719,724],'注意波线与粗横线的位置。',21,'    ')
    row('G1 至 G4',[741,742,743,744],'波线分别在左、右、两边和中间。',21,'    ')
    row('H 至 K',[734,735,736,737],'第二格较高。首尾两格为虚线边框。',21,'    ')
    for group in doc.tables[4:]:
        for example in group.rows:
            for cell in example.cells:
                pf=cell.paragraphs[0].paragraph_format
                pf.space_before=pf.space_after=Pt(3)
    title=doc.add_paragraph('§7.40  音标与近形字母','Title')
    title.paragraph_format.page_break_before=True
    doc.add_paragraph('左侧保留音标原形，右侧保留字母输入。原页见主卷第 108 页。\n请核对第三列与第四列。若字形不同，可检查排版软件是否启用了 ss05。')
    with (OUT/'contrasts-740.tsv').open(encoding='utf-8-sig') as fp:
        pairs=list(csv.DictReader(fp,delimiter='\t'))
    assert len(pairs)==18
    add=table(doc,['组号','左侧音标','右侧字母','右侧原形','右侧字母的输入'],[.95,1.05,1.05,1.05,2.40])
    expected=[]
    def char(code):
        return chr(int(code[2:],16))
    for i,r in enumerate(pairs,1):
        group,a,b,c,description=add()
        line(group,('希腊 ' if i<=12 else '西里尔 ')+str(i),10)
        left=char(r['phonetic_display_code'])
        right=char(r['display_code'])
        for cell,sample in ((a,left),(b,r['letter']),(c,right)):
            specimen(cell,sample,17)
            cell.paragraph_format.space_before=cell.paragraph_format.space_after=Pt(2)
        if r['feature']:
            assert r['feature']=='ss05=1'
            sets=element('w14:stylisticSets')
            sets.append(element('w14:stylisticSet',id=5,val=1))
            b.runs[-1]._r.get_or_add_rPr().append(sets)
        line(description,r['input_code']+('    +    ss05' if r['feature'] else ''),10)
        expected.append([left,r['letter'],right])
    note=doc.add_paragraph()
    note.paragraph_format.space_before=Pt(7)
    line(note,'第 4 组两例均可输入 U+03B2。只对右侧字母开启 ss05。第 9、10 组共用右侧字母。\n第 14 组原页换行。左侧拉丁字母和右侧西里尔字母都可能被提取为 k。',10.5,False,'465B5A')
    cmap=font.getBestCmap()
    for group in doc.tables[1:7]:
        for example in group.rows[1:]:
            assert all(ord(c) in cmap for c in example.cells[1].text)
    embed(doc)
    check=Document(TARGET)
    assert [cell.text for cell in check.tables[0].rows[1].cells]==['Ch','Ch',forms(333)]
    assert len(check.element.xpath('.//w14:ligatures[@w14:val="all"]'))==1
    saved=[ord(c)-0xf0000 for group in check.tables[2:4] for item in group.rows[1:]
           for c in item.cells[1].text if c!=' ']
    assert saved==used160
    assert len(check.element.xpath('.//w14:stylisticSet[@w14:id="4"]'))==2
    assert [ord(c)-0xf0000 for group in check.tables[5:7] for item in group.rows[1:]
            for c in item.cells[1].text if ord(c)>=0xf0000]==used
    assert len(check.element.xpath('.//w14:stylisticSet[@w14:id="5"]'))==8
    assert [[cell.text for cell in row.cells[1:4]] for row in check.tables[7].rows[1:]]==expected
    assert all(ord(c) in cmap for pair in expected for c in pair)
    print(TARGET.name,'50 + 93 forms, italic sets, figure 4.4, 18 contrasts, embedded regular face')


if __name__=='__main__':
    build()

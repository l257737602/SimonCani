"""Build and verify the editable MAIN transcription, including its comparison tables."""
from collections import Counter
from contextlib import closing
import csv
from io import BytesIO
from itertools import groupby
import sqlite3

from docx.enum.text import WD_ALIGN_PARAGRAPH as Align
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.text.paragraph import Paragraph
import pypdfium2 as pdfium
from PIL import Image, ImageOps

from main_transcribe import (BASE, LAST, PLATES, WORK, PDFS, SECTION, CAPTIONS,
                             transcribe, full, spelling, SPELLING, GREEK)
import main_forms
import main_ten as ten
import main_tail as tail
from main_forms import FAMILY, FONT
from transcribe_word import (Document, element, qn, Pt, NAME, FALLBACK, embed,
                             appearance, style_document, write_line, write_index, ABBREV)

TARGET = BASE.with_suffix('.docx')
# A title occupies the whitespace beside each of these figures. Only those
# text objects are removed on a transient PDFium page before rendering it.
OVERLAP = {'7.2':(180,576,596,2), '8.8':(200,745,763,2), '8.20':(280,664,682,5),
           '10.9.7':(215,503,597,9), '10.9.12':(300,735,765,5)}
RIGHT_CAPTION = {'11.4':(300,70,92), '11.8':(317,430,450)}
# Widths in points, body size and leading. Each comparative entry is a cell.
GRID = {
    23: ((143,143,143),12.5,15),
    24: ((143,143,143),11.5,14),
    51: ((216,216),13,16),
    56: ((72,70,73,66,74,77),11.5,14.5),
    60: ((143,143,143),11.5,16),
    166: ((218,218),11,14.5),
    167: ((218,218),11,15),
    171: ((239,197),11.5,14),
}


def format_part(part):
    s,t = part
    if s < -tail.SUBSCRIPT:
        return FAMILY,False,False,'subscript',False,False
    font,italic,small,raised,abbr,split = appearance(part)
    if s in GREEK or (len(t)==1 and ord(t)>=0xf2000):
        # The two Greek examples are upright. Italic bases in an assembled
        # form already have their own slant.
        return FAMILY,False,False,s<0,False,False
    return (FAMILY if font==NAME else font, italic or s in (984,1006,1008,1010,1039,1040,1041,1568,2685),
            small or s in (1426,1427,1428),
            raised or s<0 or s in (1039,1040,1041,1568), abbr, split)


def picture(p,line,index,pdf,plates=PLATES,volume='MAIN',source_page=None,scale=1.):
    _,(left,bottom,right,top),number = plates[line.key]
    page = pdf[(source_page or line.page)-1]
    if number in RIGHT_CAPTION:
        start,low,high = RIGHT_CAPTION[number]
        exclude = [o for o in page.get_objects(filter=[pdfium.raw.FPDF_PAGEOBJ_TEXT])
                   if o.get_bounds()[0]>start and low<o.get_bounds()[1]<high]
        assert len(exclude)==2
        for obj in exclude:
            page.remove_obj(obj)
            obj.close()
    if number in OVERLAP:
        limit,low,high,count = OVERLAP[number]
        exclude = [o for o in page.get_objects(filter=[pdfium.raw.FPDF_PAGEOBJ_TEXT])
                   if o.get_bounds()[2]<limit and low<o.get_bounds()[1]<high]
        assert len(exclude)==count
        for obj in exclude:
            page.remove_obj(obj)
            obj.close()
    w,h = page.get_size()
    bitmap = page.render(scale=5,crop=(left,bottom,w-right,h-top))
    stream = BytesIO()
    bitmap.to_pil().save(stream,format='PNG')
    bitmap.close()
    page.close()
    p._p.append(element('w:bookmarkStart',id=index,name=line.mark))
    width = min(right-left,435,650*(right-left)/(top-bottom))
    if number in ('10.6.5.2','10.9.8','10.9.9','10.9.10','10.9.15'):
        width *= .9
    img = p.add_run().add_picture(stream,width=Pt(width*scale))
    img._inline.docPr.set('name',volume+' '+number)
    alt = {'§10.6.5.2':'Laryngogram shared by the five entries.',
           '12.4':'Tonograms for practice with tones.',
           '12.5':'Further tonograms for possible exercises.'}.get(number,'Section ornament.')
    img._inline.docPr.set('descr',f'{volume} {line.page}, {number}. '+(line.reading or alt))
    p._p.append(element('w:bookmarkEnd',id=index))


def make_doc(volume='MAIN',last=LAST,chapters='7–14',family=FAMILY):
    doc = Document()
    doc.core_properties.title = 'Natural Phonetics & Tonetics · '+chapters
    doc.core_properties.author = 'Luciano Canepari'
    s = doc.sections[0]
    s.page_width,s.page_height = Pt(595),Pt(842)
    s.top_margin,s.bottom_margin = Pt(60),Pt(40)
    s.left_margin = s.right_margin = Pt(76)
    normal = doc.styles['Normal']
    normal.font.name,normal.font.size = family,Pt(13.5)
    normal.paragraph_format.space_before=normal.paragraph_format.space_after=Pt(0)
    style_document(doc,volume,last)
    for style in doc.styles:
        if style.name.startswith('NPT '):
            style.font.name = family
            style.paragraph_format.left_indent = style.paragraph_format.right_indent = Pt(4)
    return doc


def add_block(doc,lines,previous):
    l = lines[0]
    kind = l.role
    style = {'note':'notation','update':'notation'}.get(kind,kind)
    p = doc.add_paragraph(style='NPT '+style)
    fmt = p.paragraph_format
    size = 13.5
    if kind=='title':
        fmt.page_break_before = l.page!=1
        fmt.space_after = Pt(14 if l.page in (31,91) else 34)
        size = 24 if l.page in (62,132) else 27
    elif kind=='subhead':
        size = 14
        fmt.left_indent = Pt(18)
        if l.key in ((63,0),(64,0),(65,0)) or 96<=l.page<=128:
            fmt.page_break_before = True
            fmt.space_before = Pt(0)
        if previous=='title':
            fmt.space_before = Pt(0)
    elif kind=='caption':
        fmt.space_before,fmt.space_after = Pt(9),Pt(2)
        fmt.keep_with_next = fmt.keep_together = True
        # Keep the caption with the chart in readers that ignore keepNext
        # for drawings and tables.
        if l.key in ((14,1132),(16,1799),(45,20),(53,544),(56,2949),(90,2247),(92,81)):
            fmt.page_break_before = True
            fmt.space_before = Pt(0)
        fmt.line_spacing = Pt(15)
        size = 12
    elif kind=='plate':
        if l.page in (93,94):
            fmt.page_break_before = True
        fmt.line_spacing = 1.0
        fmt.alignment = Align.CENTER
        fmt.space_after = Pt(8)
        fmt.keep_together = True
    elif kind=='update':
        fmt.keep_with_next = True
        fmt.space_after = Pt(28)
        fmt.line_spacing = Pt(16)
        size = 12.5
    elif kind=='item':
        offset = 93 if l.page==104 else 59
        fmt.left_indent = Pt(4+offset)
        fmt.first_line_indent = Pt(-offset)
        fmt.tab_stops.add_tab_stop(Pt(4+offset))
        fmt.alignment = Align.LEFT
        fmt.line_spacing = Pt(14.75)
        fmt.keep_together = True
        size = 11.5
    elif kind=='section' and 96<=l.page<=131:
        fmt.keep_with_next = True
        fmt.space_before = Pt(0 if previous=='subhead' else 11)
        fmt.space_after = Pt(3)
    elif kind=='note':
        size = 11.5
        fmt.keep_together = True
        fmt.space_before,fmt.space_after = Pt(5),Pt(10)
        fmt.line_spacing = Pt(14)
    elif previous in ('title','subhead','update'):
        fmt.space_before = Pt(0)
    if 96<=l.page<=145 and kind in ('section','paragraph'):
        size = 12.5 if l.page>=132 else 13
        fmt.line_spacing = Pt(15.5)
    if l.page>=96 and kind=='caption':
        size = 11.5
        fmt.space_before = Pt(6)
        fmt.line_spacing = Pt(14)
    if l.page>=146 and kind in ('section','paragraph'):
        size = 13
        fmt.line_spacing = Pt(15.5)
    if l.page in (169,194,218) and kind=='title':
        fmt.space_after = Pt(5)
    if l.key in tail.SUBTITLES:
        size = 17
        fmt.line_spacing = Pt(21)
        fmt.space_after = Pt(23)
    if l.page==168:
        fmt.alignment = Align.CENTER
        if not l.figure:
            size,after = {0:(32,50), 16:(16,0), 69:(16,0), 104:(16,47),
                          158:(15,9), 194:(25,32), 217:(15,7), 241:(25,64)}[l.key[1]]
            fmt.line_spacing = Pt(size+6)
            fmt.space_after = Pt(after)
        elif l.key[1]==157:
            fmt.space_after = Pt(47)
    if l.key in ten.BREAKS or l.key in tail.BREAKS:
        fmt.page_break_before = True
        fmt.space_before = Pt(0)
    return p,size,kind in ('title','subhead')


def add_table(doc,lines,index):
    page = lines[0].page
    widths,size,lead = GRID[page]
    cells = {l.cell:l for l in lines}
    assert len(cells)==len(lines)
    height = max(i for i,j in cells)+1
    if page==167:
        # Keep the two column pairs on separate pages. A paragraph between
        # the tables also prevents Word from merging adjacent w:tbl nodes.
        separator = doc.add_paragraph().paragraph_format
        separator.page_break_before = True
        separator.line_spacing = Pt(1)
    table = doc.add_table(rows=height,cols=len(widths))
    table.autofit = False
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    for col,width in zip(table.columns,widths):
        col.width = Pt(width)
    for i,row in enumerate(table.rows):
        row._tr.get_or_add_trPr().append(element('w:cantSplit'))
        for j,cell in enumerate(row.cells):
            cell.width = Pt(widths[j])
            p = cell.paragraphs[0]
            fmt = p.paragraph_format
            fmt.line_spacing = Pt(lead)
            fmt.keep_together = True
            fmt.keep_with_next = i<height-1 or page==23
            if page==56 and j:
                fmt.alignment = Align.CENTER
            if page in (23,24,51,60) and i==0:
                fmt.space_before = Pt(7)
            if i==height-1:
                fmt.space_after = Pt(6)
            l = cells.get((i,j))
            if l is None:
                continue
            index += 1
            if page in (166,167):
                fmt.left_indent = Pt(20)
                if '\t' in l.text:
                    fmt.first_line_indent = Pt(-20)
                    fmt.tab_stops.add_tab_stop(Pt(20))
            heading = (page==51 and i==0) or (page==56 and i<2) or (page==171 and i%5==0)
            if page==171 and not heading and j==0:
                fmt.left_indent = Pt(14)
            write_line(p,l,index,size,heading,format_part)
    return index


def numbered_paragraphs(doc):
    # python-docx's doc.paragraphs omits all paragraphs in table cells.
    for i,node in enumerate(doc.element.body.xpath('.//w:p'),1):
        yield i,Paragraph(node,doc)


def check_contoids(lines):
    # Check both the exact source positions and the searchable spelling.
    # A word can wrap across two lines, e.g. dilution on PDF page 86.
    by_seq = {(l.page,r['seq']):(l.mark,r['sid']) for l in lines.values()
              if 68<=l.page<=90 for r in l.items}
    tested = Counter()
    with closing(sqlite3.connect((WORK/'pages.sqlite').as_uri()+'?mode=ro',uri=True)) as db:
        for page,seq,ids,kind,codes in db.execute(
                "SELECT page,paint_seq,shape_ids,kind,input_codes FROM readings WHERE doc=1 "
                "AND page BETWEEN 68 AND 90 AND kind IN ('例词','附标组合','部件组','对照')"):
            marks,shapes = zip(*(by_seq[page,int(n)] for n in seq.split()))
            assert shapes==tuple(map(int,ids.split()))
            text = ''.join(lines[k].reading for k in dict.fromkeys(marks))
            expected = spelling(codes)
            if len(shapes)==len(expected):
                expected = ''.join(SPELLING.get(s,t) if t==chr(0xf0000+s) else t
                                   for s,t in zip(shapes,expected))
            assert expected.replace(' ','') in text.replace(' ',''), (page,seq,kind)
            tested[kind] += 1
    assert tested=={'例词':92,'附标组合':53,'部件组':43,'对照':3}


def check_ten(lines):
    # Use the earlier visual inventories as an independent test. Subsection
    # and position, not the potentially duplicated printed number, identify
    # each pair. Never copy a reading from one side of a pair to the other.
    source = {(l.page,r['seq']):(l,r['sid']) for l in lines.values()
              if 91<=l.page<=145 for r in l.items}

    def locate(page,seq,shapes):
        hits = [source[int(page),int(i)] for i in seq.split()]
        assert [s for l,s in hits]==list(map(int,shapes.split()))
        assert all(l is hits[0][0] for l,s in hits)
        return hits[0][0]

    def rows(name):
        with (WORK.parent/(name+'.tsv')).open(encoding='utf-8-sig') as f:
            return list(csv.DictReader(f,delimiter='\t'))

    used = set()
    for name,total in [('nasals',108),('stops',192),('details',351)]:
        records = rows(name)
        assert len(records)==total
        for d in records:
            item = locate(d['list_page'],d['list_seq'],d['list_sid'])
            assert item.mark not in used
            used.add(item.mark)
            if d['section']=='10.8.6':
                assert item.role=='section'
            else:
                assert item.role=='item' and item.text.count('\t')==1
                assert item.reading.split('\t')[0].endswith(d['list_no'].replace('–','-'))
            number = d.get('figure',d['section'])
            if d['figure_seq']:
                plate = locate(d['figure_page'],d['figure_seq'],d['figure_sid'])
                assert PLATES[plate.key][2]==number
            else:
                assert d['section']=='10.6.5.2' and number=='10.6.5.2 旁图'
                assert lines['MAIN_123_larynx'].role=='plate'
    assert used=={k for k,l in lines.items() if l.role=='item'} | {'MAIN_131_212'}
    assert {l.key for l in lines.values() if l.role=='item'
            and l.text.count('[')!=l.text.count(']')}==ten.OPEN_BRACKETS
    appendix = rows('appendix')
    assert len(appendix)==891
    for d in appendix:
        locate(d['page'],d['paint_seq'],d['shape_ids'])
    assert 'Ch 8' in lines['MAIN_137_420'].reading
    assert chr(0xf0000+2756)+' 8' in lines['MAIN_137_420'].text
    assert chr(0xf0000+2748)*2 in lines['MAIN_133_1524'].text
    assert len(lines['MAIN_118_1138'].forms)==4
    assert any(len(g)==4 for g,_ in lines['MAIN_118_1221'].forms.values())
    assert sum(e.startswith('repeat-mark@') for l in lines.values() for e in l.edits)==31


def check(doc,paras,headers,count,cmap):
    lines = {l.mark:l for p in paras for l in p}
    assert count==len(lines)==sum(map(len,paras))
    actual = Counter()
    for number,p in numbered_paragraphs(doc):
        refs = [n.get(qn('w:name')) for n in p._p.xpath('./w:bookmarkStart')]
        assert p.text==''.join(lines[k].text for k in refs if not lines[k].figure)
        assert '  ' not in p.text and 'Ç' not in p.text
        for k in refs:
            assert lines[k].para==0
            lines[k].para = number
        for r in p.runs:
            if not r.text:
                continue
            if 'ᾢ' in r.text:
                assert not r.italic
            if r.font.name==FAMILY:
                assert all(c=='\t' or ord(c) in cmap for c in r.text)
            else:
                assert r.font.name==FALLBACK and set(r.text)<=set('ọìēúūāĭŭ∅êù\u0301')
            if r._r.xpath('./w:rPr/w14:ligatures[@w14:val="all"]'):
                actual[r.text]+=1
    assert all(l.para for l in lines.values())
    for name in ('bookmarkStart','bookmarkEnd'):
        assert [int(n.get(qn('w:id'))) for n in doc.element.xpath('.//w:'+name)]==list(range(1,count+1))
    assert len(doc.tables)==len(GRID)
    assert Counter(l.page for l in lines.values() if l.cell)=={
        23:80,24:107,51:54,56:47,60:78,166:86,167:74,171:36}
    assert all(len(s)==1 for s in paras if s[0].figure or s[0].cell)
    assert len([l for l in lines.values() if l.role=='caption'])==len(CAPTIONS)==137
    for i,p in enumerate(paras):
        if p[0].role=='caption':
            next_line = paras[i+1][0]
            if p[0].page==171:
                assert next_line.cell==(0,0) and full(p).startswith('fig 12 .1 Scale')
                continue
            label = '8.11' if next_line.cell else PLATES[next_line.key][2]
            assert full(p).startswith(('f ' if label=='8.8' else 'fig ')+label+'.')
    assert len(doc.inline_shapes)==len(PLATES)
    for shape,(key,(_,_,label)) in zip(doc.inline_shapes,PLATES.items(),strict=True):
        assert shape._inline.docPr.get('descr').startswith(f'MAIN {key[0]}, {label}. ')
        img, = shape._inline.xpath('.//a:blip')
        data = doc.part.related_parts[img.get(qn('r:embed'))].blob
        with Image.open(BytesIO(data)) as image:
            a,b,x,y = ImageOps.invert(image.convert('L')).getbbox()
            assert min(a,b,image.width-x,image.height-y)>0, (label,a,b,x,y)

    # The printed edition uses 8.38 twice, on PDF 64 and 66.
    numbers = [SECTION.match(full(p))[1] for p in paras if p[0].role=='section']
    assert numbers==([f'7.{n}' for n in range(46)] + [f'8.{n}' for n in range(1,36)]
                     + ['8.38','8.37','8.38','8.39'] + [f'9.{n}' for n in range(1,34)]
                     + ten.section_numbers() + list(tail.section_numbers()))
    with (WORK.parent/'chapter-refs.tsv').open(encoding='utf-8-sig') as f:
        refs = {(int(r['page']),int(r['seq'])):r['printed_reference']
                for r in csv.DictReader(f,delimiter='\t')
                if r['doc']=='1' and int(r['page'])<=LAST}
    expected = Counter()
    for par in paras:
        if par[0].figure:
            continue
        text,offset = full(par),0
        for l in par:
            seq = iter(r['seq'] for r in l.items if r['sid']==333)
            for s,t in l.parts:
                if s==333:
                    ref = refs.pop((l.page,next(seq)))
                    assert text.startswith(ref,offset),(l.key,ref)
                if s in ABBREV:
                    expected[t]+=1
                offset+=len(t)
            assert next(seq,None) is None
    assert not refs and actual==expected and actual['Ch']==46
    example = ''.join(l.reading for l in lines.values() if l.page==28)
    assert '[fi, fi], [fl, fl], [ff, ff], [ffi, ffi], [ffl, ffl]' in example
    by_key = {p[0].key:full(p) for p in paras}
    assert all(c in by_key[28,0] for c in 'ﬁﬂﬀﬃﬄ')
    assert 't͡s]' in lines['MAIN_12_3131'].text
    assert 'articulatory one' in next(full(p) for p in paras if p[-1].page==3)
    assert '˥' in by_key[20,903] and chr(0xf103a) in by_key[20,903]
    assert sum(e.startswith('tone@') for l in lines.values() for e in l.edits)==10
    assert [l.key for l in lines.values() if l.text.startswith('8.38. ')]==[(64,891),(66,56)]
    assert len([l for l in headers if l.role=='header'])==218
    greek = lines['MAIN_86_3024']
    assert 'chéri (χᾢρι)' in greek.reading and 'géiso (γεσο)' in greek.reading
    assert all(chr(r['cp']) in greek.text for r in greek.items
               if 3072<=r['seq']<=3075 or 3094<=r['seq']<=3097)
    assert 'umhlaba' in lines['MAIN_87_2031'].reading
    assert 'Llanelli' in lines['MAIN_87_2111'].reading
    assert 'ːː' in by_key[89,587]
    check_contoids(lines)
    check_ten(lines)
    with closing(sqlite3.connect((WORK/'pages.sqlite').as_uri()+'?mode=ro',uri=True)) as db:
        tail.check_readings(db,lines)
    assert sum(len(r.text) for p in doc.paragraphs for r in p.runs if r.font.subscript)==54


def build():
    paras,headers = transcribe()
    cmap = main_forms.build(l for p in paras for l in p)
    doc = make_doc()
    index,previous = 0,None
    with pdfium.PdfDocument(str(PDFS[1])) as pdf:
        for grid,group in groupby(paras,lambda p:p[0].page if p[0].cell else 0):
            if grid:
                index = add_table(doc,[p[0] for p in group],index)
                previous = 'table'
                continue
            for lines in group:
                p,size,bold = add_block(doc,lines,previous)
                previous = lines[0].role
                for l in lines:
                    index+=1
                    if l.figure:
                        picture(p,l,index,pdf)
                    else:
                        write_line(p,l,index,size,bold,format_part)
    embed(doc,TARGET,FONT,FAMILY)
    check(Document(TARGET),paras,headers,index,cmap)
    write_index(paras,headers,base=BASE,cover=False,cells=True)
    print(TARGET,index,'bookmarks,',len(doc.tables),'tables,',len(PLATES),'pictures')


if __name__=='__main__':
    build()

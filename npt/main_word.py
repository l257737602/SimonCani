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
from main_forms import FAMILY, FONT
from transcribe_word import (Document, element, qn, Pt, NAME, FALLBACK, embed,
                             appearance, style_document, write_line, write_index, ABBREV)

TARGET = BASE.with_suffix('.docx')
# A title occupies the whitespace beside each of these figures. Only those
# text objects are removed on a transient PDFium page before rendering it.
OVERLAP = {'7.2':(180,576,596,2), '8.8':(200,745,763,2), '8.20':(280,664,682,5)}
# Widths in points, body size and leading. Each comparative entry is a cell.
GRID = {
    23: ((143,143,143),12.5,15),
    24: ((143,143,143),11.5,14),
    51: ((216,216),13,16),
    56: ((72,70,73,66,74,77),11.5,14.5),
    60: ((143,143,143),11.5,16),
}


def format_part(part):
    s,t = part
    font,italic,small,raised,abbr,split = appearance(part)
    if s in GREEK or (len(t)==1 and ord(t)>=0xf2000):
        # The two Greek examples are upright. Italic bases in an assembled
        # form already have their own slant.
        return FAMILY,False,False,False,False,False
    return (FAMILY if font==NAME else font, italic or s in (984,1006,1008,1010,1039,1040,1041,1568),
            small or s in (1426,1427,1428),
            raised or s<0 or s in (1039,1040,1041,1568), abbr, split)


def picture(p,line,index,pdf):
    _,(left,bottom,right,top),number = PLATES[line.key]
    page = pdf[line.page-1]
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
    img = p.add_run().add_picture(stream,width=Pt(width))
    img._inline.docPr.set('name','MAIN '+number)
    img._inline.docPr.set('descr',f'MAIN {line.page}, {number}. '+
                          (line.reading or 'Section ornament.'))
    p._p.append(element('w:bookmarkEnd',id=index))


def make_doc():
    doc = Document()
    doc.core_properties.title = 'Natural Phonetics & Tonetics · 7–9'
    doc.core_properties.author = 'Luciano Canepari'
    s = doc.sections[0]
    s.page_width,s.page_height = Pt(595),Pt(842)
    s.top_margin,s.bottom_margin = Pt(60),Pt(40)
    s.left_margin = s.right_margin = Pt(76)
    normal = doc.styles['Normal']
    normal.font.name,normal.font.size = FAMILY,Pt(13.5)
    normal.paragraph_format.space_before=normal.paragraph_format.space_after=Pt(0)
    style_document(doc,'MAIN',LAST)
    for style in doc.styles:
        if style.name.startswith('NPT '):
            style.font.name = FAMILY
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
        fmt.space_after = Pt(14 if l.page==31 else 34)
        size = 27 if l.page!=62 else 24
    elif kind=='subhead':
        size = 14
        fmt.left_indent = Pt(18)
        if l.key in ((63,0),(64,0),(65,0)):
            fmt.page_break_before = True
            fmt.space_before = Pt(0)
        if previous=='title':
            fmt.space_before = Pt(0)
    elif kind=='caption':
        fmt.space_before,fmt.space_after = Pt(9),Pt(2)
        fmt.keep_with_next = fmt.keep_together = True
        # Keep the caption with the chart in readers that ignore keepNext
        # for drawings and tables.
        if l.key in ((14,1132),(16,1799),(45,20),(53,544),(56,2949),(90,2247)):
            fmt.page_break_before = True
            fmt.space_before = Pt(0)
        fmt.line_spacing = Pt(15)
        size = 12
    elif kind=='plate':
        fmt.line_spacing = 1.0
        fmt.alignment = Align.CENTER
        fmt.space_after = Pt(8)
        fmt.keep_together = True
    elif kind=='update':
        fmt.keep_with_next = True
        fmt.space_after = Pt(28)
        fmt.line_spacing = Pt(16)
        size = 12.5
    elif kind=='note':
        size = 11.5
        fmt.keep_together = True
        fmt.space_before,fmt.space_after = Pt(5),Pt(10)
        fmt.line_spacing = Pt(14)
    elif previous in ('title','subhead','update'):
        fmt.space_before = Pt(0)
    return p,size,kind in ('title','subhead')


def add_table(doc,lines,index):
    page = lines[0].page
    widths,size,lead = GRID[page]
    cells = {l.cell:l for l in lines}
    assert len(cells)==len(lines)
    height = max(i for i,j in cells)+1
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
            heading = (page==51 and i==0) or (page==56 and i<2)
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
                assert all(ord(c) in cmap for c in r.text)
            else:
                assert r.font.name==FALLBACK and set(r.text)<=set('ọìēúūāĭŭ∅êù\u0301')
            if r._r.xpath('./w:rPr/w14:ligatures[@w14:val="all"]'):
                actual[r.text]+=1
    assert all(l.para for l in lines.values())
    for name in ('bookmarkStart','bookmarkEnd'):
        assert [int(n.get(qn('w:id'))) for n in doc.element.xpath('.//w:'+name)]==list(range(1,count+1))
    assert len(doc.tables)==len(GRID)
    assert Counter(l.page for l in lines.values() if l.cell)=={23:80,24:107,51:54,56:47,60:78}
    assert all(len(s)==1 for s in paras if s[0].figure or s[0].cell)
    assert len([l for l in lines.values() if l.role=='caption'])==len(CAPTIONS)==32
    for i,p in enumerate(paras):
        if p[0].role=='caption':
            next_line = paras[i+1][0]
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
                     + ['8.38','8.37','8.38','8.39'] + [f'9.{n}' for n in range(1,34)])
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
    assert not refs and actual==expected and actual['Ch']==26
    example = ''.join(l.reading for l in lines.values() if l.page==28)
    assert '[fi, fi], [fl, fl], [ff, ff], [ffi, ffi], [ffl, ffl]' in example
    by_key = {p[0].key:full(p) for p in paras}
    assert all(c in by_key[28,0] for c in 'ﬁﬂﬀﬃﬄ')
    assert 't͡s]' in lines['MAIN_12_3131'].text
    assert 'articulatory one' in next(full(p) for p in paras if p[-1].page==3)
    assert '˥' in by_key[20,903] and chr(0xf103a) in by_key[20,903]
    assert sum(e.startswith('tone@') for l in lines.values() for e in l.edits)==10
    assert [l.key for l in lines.values() if l.text.startswith('8.38. ')]==[(64,891),(66,56)]
    assert len([l for l in headers if l.role=='header'])==87
    greek = lines['MAIN_86_3024']
    assert 'chéri (χᾢρι)' in greek.reading and 'géiso (γεσο)' in greek.reading
    assert all(chr(r['cp']) in greek.text for r in greek.items
               if 3072<=r['seq']<=3075 or 3094<=r['seq']<=3097)
    assert 'umhlaba' in lines['MAIN_87_2031'].reading
    assert 'Llanelli' in lines['MAIN_87_2111'].reading
    assert 'ːː' in by_key[89,587]
    check_contoids(lines)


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

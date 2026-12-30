"""Reconstruct chapter 22 across its two original PDFs, without using copy text."""
from collections import Counter
from contextlib import ExitStack, closing
from dataclasses import dataclass
from itertools import groupby
from math import ceil, floor
import re
import sqlite3

import numpy as np
import pypdfium2 as pdfium
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH as Align

from main_forms import ink_bounds
from main_transcribe import SEARCH, SPELLING, join
from main_word import make_doc, picture, numbered_paragraphs
from transcribe import Line, WORK, PDFS, BOOK_HASHES, SPACE, pm, read, sha
from transcribe_word import (CM, NAME, Document, Pt, appearance, element, embed,
                             write_index, write_line)
import transcription_review as review

BASE = WORK/'NPT-22'
TARGET = BASE.with_suffix('.docx')
VOLUME = 'DL22'
IDS = (2,3)
LAST = 44
SECTION = re.compile(r'^(22\.(?:0\.[123]|\d+))\. ')
CONTENTS = [(1,'22.0 · Dead languages'),(3,'22.1 · Old Latin'),(8,'22.11 · Galego-Portuguese'),
            (13,'22.21 · Middle English'),(18,'22.31 · Proto-Slavic'),(19,'22.34 · Ancient Greek'),
            (20,'22.34 · 希腊字母表'),(24,'22.41 · Proto-Semitic'),(27,'22.46 · Akkadian'),
            (29,'22.51 · Lydian'),(34,'22.61 · Late Proto-Indo-European'),
            (39,'22.70 · Old Mandarin Chinese'),(44,'22.80 · Olmec')]
# The printed Greek and a phonetic symbol can share one Unicode spelling.
# Keep the dedicated outlines where necessary. Several others, such as
# xi, already have their own Greek Unicode slot with the correct slant.
EXACT = {*pm.GREEK,695,996,3151,350,403,404,475,487,488,693,812,984}
ALIASES = SEARCH | {996:'χ',3151:'ἵ',3118:'ȳ',1228:'ī',1232:'ï',2302:'⁰'}
ITEMS = {597:(598,600),690:(692,694),787:(789,791)}
# Book page 458: each Greek letter, transliteration and pronunciation
# has a distinct origin. The whole row is painted as a single PDF line.
COLUMNS = (96,117,146,308,337,367)
# Keep descriptions with the corresponding diagrams. Break before a language,
# not at a PDF page boundary in the middle of its text or vowel charts.
STARTS = {1,2,3,*range(4,35,2),*range(35,44,2),*range(44,53,2),
          *range(53,62,2),*range(62,82,2)}
SCALE = {4:.88,10:.91,20:.92,22:.91,34:.94,37:.8,48:.92,
         55:.86,57:.82,59:.87,62:.91,70:.86}


def source(q):
    return (2,q,438+q) if q<=26 else (3,q-26,438+q)


@dataclass
class Entry(Line):
    cell: tuple = ()
    section: str = ''
    rect: tuple = ()

    @property
    def y(self):
        return self.rect[3] if self.figure else self.items[0]['y']

    @property
    def mark(self):
        return f'{VOLUME}_{self.page}_{self.key[1]}'

    @property
    def spans(self):
        return ((self.items[0]['seq'],self.items[-1]['seq']),)

    @property
    def reading(self):
        return ''.join(ALIASES.get(s,SPELLING.get(s,t)) if s in EXACT or t==chr(0xf0000+s)
                       else t for s,t in self.parts)


def format_part(part):
    s,t = part
    if s in EXACT:
        return NAME,False,False,False,False,False
    return appearance(part)


def decode(line,widths):
    tabs = ITEMS.get(line.key[1],()) if line.page==20 else ()
    prev = None
    for r in line.items:
        s = r['sid']
        if prev is not None:
            a = prev['sid']
            gap = (r['x']-prev['x'])/prev['em']-widths[a]
            if r['seq'] in tabs:
                line.parts.append((0,'\t'))
                line.note('tab',r)
            elif line.figure and (gap>1. or gap<-.7 or abs(prev['y']-r['y'])>2):
                line.parts.append((0,' | '))
            elif gap>.15 and a not in SPACE and s not in SPACE:
                line.parts.append((0,' '))
                line.note('space',r)
        t = chr(r['cp']) if s in EXACT else SPELLING.get(s,chr(r['cp']))
        if t==' ' and (not line.parts or line.parts[-1][1]==' '):
            line.note('trim',r)
        else:
            line.parts.append((s,t))
        prev = r
    if line.parts and line.parts[-1][1]==' ':
        line.note('trim',prev)
        line.parts.pop()


def table_cells(line,row):
    def column(r):
        return sum(r['x']>=x-1 for x in COLUMNS[1:])
    # Only the *start* of a field needs to match the tab stop.
    for j,items in groupby(line.items,key=column):
        values = list(items)
        assert abs(values[0]['x']-COLUMNS[j])<1,(row,j,values[0]['seq'])
        yield Entry(20,values,role='cell',cell=(row,j))


def band(line):
    em = round(line.items[0]['em'],2)
    assert all(round(r['em'],2)==em for r in line.items)
    return {31.46:'title',13.31:'header',13.91:'text',12.1:'plate',10.89:'plate'}[em]


def page_lines(db,q,pdf):
    d,p,_ = source(q)
    rows = list(db.execute('SELECT seq,x,y,em,rotated,sid,cp FROM evidence '
                           'WHERE doc=? AND page=? ORDER BY seq',(d,p)))
    assert rows and [r['seq'] for r in rows]==list(range(len(rows)))
    lines = []
    for r in rows:
        assert not r['rotated']
        if not lines or abs(r['y']-lines[-1].y)>.05:
            lines.append(Entry(q,[]))
        lines[-1].items.append(r)
    lines.sort(key=lambda l:-l.y)
    result = []
    # Labels use a smaller size. Use the white gutters between blocks of
    # type to measure the enclosing drawings, including vector-only ink.
    page = pdf[p-1]
    height = page.get_height()
    bitmap = page.render(scale=2,grayscale=True)
    ink = bitmap.to_numpy().squeeze()<250
    bitmap.close()
    page.close()
    prose = [l.y for l in lines if band(l)!='plate']
    for kind,group in groupby(lines,key=band):
        block = list(group)
        if kind=='plate':
            hi = min(y for y in prose if y>block[0].y)-4
            lo = max((y for y in prose if y<block[-1].y),default=0)+13
            start,end = ceil(2*(height-hi)),floor(2*(height-lo))
            yy,xx = np.where(ink[start:end])
            left, right = floor(xx.min()/2)-3,ceil(xx.max()/2)+3
            top = ceil(height-(start+yy.min())/2)+2
            bottom = floor(height-(start+yy.max())/2)-2
            assert lo<=bottom<top<=hi,(q,lo,bottom,top,hi)
            labels = sorted((r for l in block for r in l.items),key=lambda r:r['seq'])
            a,b = labels[0]['seq'],labels[-1]['seq']
            assert b-a+1==len(labels)
            rect = left,bottom,right,top
            for r in labels:
                if bounds:=ink_bounds(r['sid']):
                    x,y,u = r['x'],r['y'],r['em']/1000
                    assert left<=x+bounds[0]*u<=x+bounds[2]*u<=right
                    assert bottom<=y+bounds[1]*u<=y+bounds[3]*u<=top
            result.append(Entry(q,labels,role='plate',figure=(q,a),rect=rect))
        else:
            for i,l in enumerate(block):
                if q==20 and l.key[1]<597:
                    result.extend(table_cells(l,i))
                else:
                    l.role = kind
                    result.append(l)
    assert Counter(r['seq'] for l in result for r in l.items)==Counter(range(len(rows)))
    return result


def transcribe(pdfs):
    books = read(WORK/'books.json')
    for i,size in zip(IDS,(26,18)):
        assert sha(PDFS[i].read_bytes())==BOOK_HASHES[i]==books[i]['sha256']
        assert len(pdfs[i])==size
    widths = [s['width']/1000 for s in read(WORK/'shapes.json')]
    paras,headers,plates = [],[],{}
    prose,section = None,''
    with closing(sqlite3.connect((WORK/'pages.sqlite').as_uri()+'?mode=ro',uri=True)) as db:
        db.row_factory = sqlite3.Row
        for q in range(1,LAST+1):
            d,_,printed = source(q)
            for l in page_lines(db,q,pdfs[d]):
                decode(l,widths)
                if l.role=='header':
                    assert str(printed) in l.text
                    headers.append(l)
                    continue
                if l.role=='text':
                    if m:=SECTION.match(l.text):
                        section = m[1]
                        l.role = 'section'
                    elif q==20 and l.key[1] in ITEMS:
                        l.role = 'item'
                    elif (q==20 and l.key[1]<918) or l.items[0]['x']<(77 if q%2 else 90):
                        l.role = 'continue'
                    else:
                        l.role = 'paragraph'
                l.section = section
                if l.figure:
                    assert section
                    plates[l.key] = (l.items[-1]['seq'],l.rect,'§'+section)
                if l.role=='continue':
                    assert prose and prose[0].section==section
                    prior = prose[-1]
                    # The Greek italic line-end hyphen has a distinct outline.
                    if prior.items[-1]['sid']==3115:
                        assert prior.key==(21,587) and prior.reading.endswith('δίφθογ-')
                        prior.note('join-hyphen',prior.items[-1])
                        prior.parts.pop()
                    else:
                        join(prior,l)
                    prose.append(l)
                    continue
                paras.append([l])
                if l.role in ('paragraph','section','item'):
                    prose = paras[-1]
    return paras,headers,plates


def table(doc,group,index):
    widths = (23,33,153,34,32,165)
    letters = {l.cell:l for l in group}
    assert len(letters)==104
    t = doc.add_table(rows=20,cols=6)
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.autofit = False
    # Use the inter-column spaces for the different widths of transliterations.
    margins = element('w:tblCellMar')
    for side in ('left','right'):
        margins.append(element('w:'+side,w=28,type='dxa'))
    t._tbl.tblPr.append(margins)
    for col,width in zip(t.columns,widths):
        col.width = Pt(width)
    for i,row in enumerate(t.rows):
        row._tr.get_or_add_trPr().append(element('w:cantSplit'))
        for j,cell in enumerate(row.cells):
            cell.width = Pt(widths[j])
            p = cell.paragraphs[0]
            fmt = p.paragraph_format
            fmt.line_spacing = Pt(15)
            fmt.keep_with_next = i<19
            if (i,j) in letters:
                index += 1
                write_line(p,letters[i,j],index,12,False,format_part)
    return index


def write_doc(pdfs,paras,plates):
    doc = make_doc(VOLUME,LAST,'22. Dead languages',NAME)
    doc.core_properties.comments = 'Chapter 22, pp. 439–482. Part 1, PDF 1–26. Part 2, PDF 1–18.'
    index,spread = 0,0
    for cells,group in groupby(paras,key=lambda para:bool(para[0].cell)):
        if cells:
            index = table(doc,[p[0] for p in group],index)
            continue
        for para in group:
            first = para[0]
            role = first.role
            if role=='section' and not first.section.startswith('22.0.'):
                section = int(first.section.split('.')[1])
                if section in STARTS:
                    spread = section
            par = doc.add_paragraph(style='NPT '+role)
            fmt = par.paragraph_format
            size = 12.5 if spread in SCALE else 13
            fmt.line_spacing = Pt(15 if size==12.5 else 15.5)
            if role=='title':
                size = 28
                fmt.line_spacing = Pt(38)
                fmt.page_break_before = False
                fmt.space_after = Pt(28)
            elif first.figure:
                fmt.line_spacing = 1.0
                fmt.alignment = Align.CENTER
                fmt.keep_together = True
                fmt.space_before,fmt.space_after = Pt(6),Pt(4)
            elif role=='item':
                size = 12
                fmt.page_break_before = first.key==(20,597)
                fmt.keep_together = True
                fmt.space_before = Pt(6)
                fmt.first_line_indent = Pt(-55)
                fmt.left_indent = Pt(59)
                fmt.tab_stops.add_tab_stop(Pt(27))
                fmt.tab_stops.add_tab_stop(Pt(59))
                fmt.alignment = Align.LEFT
            elif role=='section':
                fmt.space_before = Pt(0 if first.section=='22.0.1' else 13)
                if first.section==f'22.{spread}':
                    fmt.page_break_before = True
                    fmt.space_before = Pt(0)
                if spread:
                    fmt.keep_with_next = True
            elif spread and first.section!='22.34':
                fmt.keep_with_next = True
            for l in para:
                index+=1
                if l.figure:
                    d,p,_ = source(l.page)
                    picture(par,l,index,pdfs[d],plates,VOLUME,p,SCALE.get(spread,.97))
                else:
                    write_line(par,l,index,size,role=='title',format_part)
    embed(doc,TARGET)
    return index


def check_diagrams(plates):
    # Check for missing grids and tone contours independently of the labels.
    # Strip text only on transient PDFium pages. Never save the altered PDF.
    with ExitStack() as stack:
        pdfs = {i:stack.enter_context(pdfium.PdfDocument(str(PDFS[i]))) for i in IDS}
        for q in range(1,LAST+1):
            d,p,_ = source(q)
            page = pdfs[d][p-1]
            h = page.get_height()
            for obj in list(page.get_objects(filter=[pdfium.raw.FPDF_PAGEOBJ_TEXT])):
                page.remove_obj(obj)
                obj.close()
            bitmap = page.render(scale=2,grayscale=True)
            ink = bitmap.to_numpy().squeeze()<250
            bitmap.close()
            page.close()
            for (num,_),(_,rect,_) in plates.items():
                if num==q:
                    x,y,r,t = rect
                    patch = ink[floor(2*(h-t)):ceil(2*(h-y)),2*x:2*r]
                    assert patch.any(),(q,rect)
                    patch[:]=False
            assert not ink.any(),q


def check(paras,headers,plates,index):
    doc = Document(TARGET)
    lines = [l for para in paras for l in para]
    assert len(headers)==43 and len(lines)==index==753
    assert len(doc.tables)==1 and len(doc.inline_shapes)==len(plates)==94
    check_diagrams(plates)
    assert len(doc.tables[0].rows)==20 and len(doc.tables[0].columns)==6
    assert [p[0].section for p in paras if p[0].role=='section']==(
        ['22.0.1','22.0.2','22.0.3']+[f'22.{i}' for i in range(1,82)])
    assert {l.section for l in lines if l.figure}=={f'22.{i}' for i in range(1,82) if i!=18}
    totals = Counter()
    for l in lines+headers:
        totals[source(l.page)[0]]+=len(l.items)
    assert totals=={2:38065,3:19966}
    records = review.word_lines(doc,False,NAME)
    for l in lines:
        r = records.pop(l.mark)
        l.para = r['n']
        if l.figure:
            assert r['html'].startswith('<img')
        else:
            assert l.text==r['text'] and 'class="other' not in r['html']
            assert all(c=='\t' or ord(c) in CM for c in l.text)
    assert not records
    refs = []
    for _,p in numbered_paragraphs(doc):
        assert 'Ç' not in p.text and '  ' not in p.text
        for r in p.runs:
            assert r.font.name==NAME or not r.text
            if r.text=='Ch' and r._r.xpath('./w:rPr/w14:ligatures[@w14:val="all"]'):
                refs.append(p.text)
    assert len(refs)==3 and all(t in p for t,p in zip(('Ch 16-21','Ch 16–21','Ch 15'),refs))
    readings = '\n'.join(''.join(l.reading for l in p) for p in paras if not p[0].figure)
    for example in ('Ch 16-21','Ch 16–21','Ch 15','22.18. Cornish','22.46. Akkadian',
                    '22.81. Maya','δίφθογγος','ἵππος','Vυ\tVu\t','Vι\tVi\t'):
        assert example in readings,example
    for l in lines:
        for r in l.items:
            if r['sid'] in (3109,3126,1122):
                assert chr(r['cp']) in l.text


def annotations(pages,lines):
    # Only after transcription: compare the independent copy layer to the
    # ink. Never interpret the copy code as a spelling.
    hints = {201:'右引号 ›',1122:'图中下方的点和短横',
             3109:'声调图下的波形符号',3126:'希腊文表内的波形符号',
             333:'章号连字 Ch'}
    with closing(sqlite3.connect((WORK/'pages.sqlite').as_uri()+'?mode=ro',uri=True)) as db:
        copies = {(d,p,n):(s,t) for d,p,n,s,t in db.execute(
            "SELECT doc,page,seq,sid,raw FROM evidence WHERE doc IN (2,3) AND (raw='Ç' OR sid=333)")}
    assert Counter(copies.values())=={(201,'Ç'):40,(1122,'Ç'):29,(3109,'Ç'):1,
                                     (3126,'Ç'):1,(333,'é'):3}
    with ExitStack() as stack:
        pdfs = {i:stack.enter_context(pdfium.PdfDocument(str(PDFS[i]))) for i in IDS}
        for q,page in enumerate(pages,1):
            d,p,_ = source(q)
            w,h = pdfs[d].get_page_size(p-1)
            for row in page['rows']:
                line = lines[row['k']]
                for r in line.items:
                    key = d,p,r['seq']
                    if key not in copies:
                        continue
                    sid,raw = copies.pop(key)
                    assert sid==r['sid']
                    x,y,u = r['x'],r['y'],r['em']/1000
                    a,b,c,e = ink_bounds(sid)
                    box = ((x+a*u-1)/w,(h-y-e*u-1)/h,((c-a)*u+2)/w,((e-b)*u+2)/h)
                    item = dict(ids=str(sid),boxes=[[round(100*v,4) for v in box]],
                                ref='§'+line.section,kind='章号' if sid==333 else '复制值 '+raw,
                                label=hints[sid],note='复制值 '+raw if sid==333 else '按原形保留')
                    row.setdefault('examples',[]).append(item)
    assert not copies


def build():
    with ExitStack() as stack:
        pdfs = {i:stack.enter_context(pdfium.PdfDocument(str(PDFS[i]))) for i in IDS}
        paras,headers,plates = transcribe(pdfs)
        index = write_doc(pdfs,paras,plates)
    check(paras,headers,plates,index)
    write_index(paras,headers,base=BASE,cover=False,cells=True,source=source)
    print(TARGET,index,'bookmarks,',len(plates),'pictures')
    lines = {l.mark:l for p in paras for l in p}
    review.build(BASE,LAST,plates,IDS,VOLUME,CONTENTS,annotate=lambda pages:annotations(pages,lines))


if __name__=='__main__':
    build()

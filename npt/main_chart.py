"""Editable companion to MAIN fig. 10.1, with the original panel overlaps."""
from contextlib import closing
import csv
import sqlite3

from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH as Align
from docx.shared import RGBColor

from charts import COLS, PANELS, ROWS
from main_forms import FONT, FAMILY
from main_transcribe import WORK, spelling
from word_proof import Document, Pt, element, qn, embed, TTFont

TARGET = WORK/'NPT-10.1.docx'
INK, TEAL, LIGHT = '192F35','11625D','DFEFEB'
WIDTH = 752


def entries():
    with (WORK.parent/'contoids.tsv').open(encoding='utf-8-sig') as f:
        rows = list(csv.DictReader(f,delimiter='\t'))
    with closing(sqlite3.connect((WORK/'pages.sqlite').as_uri()+'?mode=ro',uri=True)) as db:
        events = {(p,n):(s,cp,x,y) for p,n,s,cp,x,y in db.execute(
            'SELECT page,seq,sid,cp,x,y FROM evidence WHERE doc=1 AND page BETWEEN 92 AND 94')}
    cm = TTFont(FONT).getBestCmap()
    result,unique = {},{}
    repeats = 0
    for row in rows:
        page,i,col = int(row['pdf_page']),int(row['row']),row['place_code']
        symbols = [events[page,int(n)] for n in row['paint_seq'].split()]
        assert [v[0] for v in symbols]==list(map(int,row['shape_ids'].split()))
        for n in row['overprint_seq'].split():
            sid,cp,x,y=events[page,int(n)]
            assert any((sid,cp)==(s,c) and abs(x-X)<.01 and abs(y-Y)<.01 for s,c,X,Y in symbols)
            repeats+=1
        value = ''.join(chr(cp) for _,cp,x,y in symbols)
        assert value==spelling(row['display_codes']) and all(ord(c) in cm for c in value)
        assert (col,row['place']) in COLS and unique.setdefault((i,col),value)==value
        assert row['manner']==ROWS[i-1] or (page==94 and i==4 and col in ('12.1','12.2'))
        result[page,i,col] = value
    assert len(rows)==len(result)==603 and repeats==10 and len(unique)==567
    return result


def run(p,text,size,bold=False,color=INK,font='Calibri'):
    r = p.add_run(text)
    r.font.name,r.font.size,r.bold = font,Pt(size),bold
    r.font.color.rgb = RGBColor.from_string(color)
    props=r._r.get_or_add_rPr()
    for tag in ('eastAsia','cs'):
        props.rFonts.set(qn('w:'+tag),font)
    props.insert_element_before(element('w:noProof'),'w:sz')
    props.append(element('w14:ligatures',val='none'))


def grid(doc,rows,widths,lines=True):
    table = doc.add_table(rows=rows,cols=len(widths))
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    props = table._tbl.tblPr
    borders = element('w:tblBorders')
    for tag in ('top','bottom','left','right','insideH','insideV'):
        borders.append(element('w:'+tag,val='single' if lines else 'nil',sz=5,color='ACC3C2'))
    props.append(borders)
    margins = element('w:tblCellMar')
    for side in ('left','right','top','bottom'):
        margins.append(element('w:'+side,type='dxa',w=12))
    props.append(margins)
    for col,w in zip(table.columns,widths):
        col.width = Pt(w)
    matrix=[]
    for i,row in enumerate(table.rows):
        row.height = Pt(25 if lines else 24)
        row._tr.get_or_add_trPr().append(element('w:cantSplit'))
        cells=row.cells
        matrix.append(cells)
        for c,w in zip(cells,widths):
            c.width = Pt(w)
            c.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            c.paragraphs[0].paragraph_format.line_spacing = Pt(21 if lines else 17)
    return matrix


def tint(cell,color):
    props = cell._tc.get_or_add_tcPr()
    props.insert_element_before(element('w:shd',val='clear',fill=color),'w:vAlign')


def mark(page,i,code):
    return f'F10_{page}_{i}_'+code.replace('.','_')


def targets(page,rect,records):
    """Percentages relative to the plate, for both panes of the proof."""
    left,step,start,n,offset = PANELS[page]
    x0,y0,x1,y1 = rect
    # Horizontal rules, with a midpoint between the two voicing rows
    # within each band. The final three rows are slightly shorter.
    edges = [626.5,606,584.2,563.4,542.7,521.8,501,480.1,459.2,438.4,417.7,
             396.8,375.8,355.1,334.3,313.8,292.7,271.8,251,230.2,209.7,
             188.7,169.2,149.7,130.3,112.7,91.8]
    if page!=92:
        edges[-3:] = [129.6,111.6,90.8]
    for j,(code,place) in enumerate(COLS[start:start+n]):
        x=left+j*step
        for i,manner in enumerate(ROWS,1):
            value=records.get((page,i,code))
            if not value:
                continue
            spans=page==94 and i==4 and code in ('12.1','12.2')
            if spans:
                manner='stop (−/+)'
            top,bottom=edges[i-1-int(spans)]+offset,edges[i]+offset
            box=[round(100*v,4) for v in ((x-x0)/(x1-x0),(y1-top)/(y1-y0),
                                         (min(step,x1-x-3))/(x1-x0),(top-bottom)/(y1-y0))]
            yield dict(k=mark(page,i,code),box=box,text=value,
                       label=f'{code}  {place} · {manner}',row=i)


def panel(doc,page,records,index):
    _,_,start,count,_=PANELS[page]
    columns = COLS[start:start+count]
    p = doc.add_paragraph()
    p.paragraph_format.page_break_before = page!=92
    p.paragraph_format.line_spacing = Pt(21)
    p.paragraph_format.tab_stops.add_tab_stop(Pt(320))
    run(p,f'NATURAL PHONETICS & TONETICS     /     FIG. 10.1\tMAIN {page}     ·     p. {page+74}',11,True,TEAL)
    p=doc.add_paragraph()
    p.paragraph_format.line_spacing = Pt(39)
    p.paragraph_format.space_after = Pt(9)
    run(p,'canIPA contoids',26,True)
    run(p,f'      {page-91} / 3',16,False,TEAL)
    matrix = grid(doc,len(ROWS)+1,[156]+[(WIDTH-156)/count]*count)
    for j,c in enumerate(matrix[0]):
        p=c.paragraphs[0]
        p.alignment = Align.CENTER
        tint(c,TEAL)
        run(p,columns[j-1][0] if j else 'Manner / Place',10.5,True,'FFFFFF')
    for i,manner in enumerate(ROWS,1):
        row = matrix[i]
        c=row[0]
        p=c.paragraphs[0]
        p.paragraph_format.left_indent=Pt(6)
        tint(c,LIGHT)
        run(p,manner,12,True)
        for j,(code,place) in enumerate(columns,1):
            c=row[j]
            p=c.paragraphs[0]
            p.alignment=Align.CENTER
            if j==1 and page!=92:
                tint(c,'F6EDD5')
            elif i%2==0:
                tint(c,'F2F7F6')
            value=records.get((page,i,code))
            if value is not None:
                index+=1
                p._p.append(element('w:bookmarkStart',id=index,name=mark(page,i,code)))
                run(p,value,16 if len(value)==1 else 13,False,INK,FAMILY)
                p._p.append(element('w:bookmarkEnd',id=index))
    if page==94:
        for j in (count-1,count):
            assert columns[j-1][0] in ('12.1','12.2')
            matrix[3][j].merge(matrix[4][j])
    p=doc.add_paragraph()
    p.paragraph_format.space_before=Pt(14)
    p.paragraph_format.space_after=Pt(3)
    run(p,'Places of articulation',15,True,TEAL)
    n=(count+2)//3
    legend=grid(doc,n,[WIDTH/3]*3,False)
    for j,(code,place) in enumerate(columns):
        c=legend[j%n][j//n]
        p=c.paragraphs[0]
        p.paragraph_format.left_indent=Pt(31)
        p.paragraph_format.first_line_indent=Pt(-28)
        p.paragraph_format.tab_stops.add_tab_stop(Pt(31))
        run(p,code+'\t',11,True,TEAL)
        run(p,place,11.5)
    p=doc.add_paragraph()
    p.paragraph_format.space_before=Pt(12)
    run(p,'The first column on sheets 2 and 3 repeats the previous sheet’s last column. '
          'The two laryngeal stops each span both voicing rows.',10.5,False,TEAL)
    return index


def build():
    doc=Document()
    doc.core_properties.title='Natural Phonetics & Tonetics · Fig. 10.1 · canIPA contoids'
    doc.core_properties.author='Luciano Canepari'
    doc.core_properties.comments='Editable matrix reconstructed from MAIN 92–94. Column key below each panel.'
    sec=doc.sections[0]
    sec.page_width,sec.page_height=Pt(842),Pt(1191)
    sec.top_margin,sec.bottom_margin=Pt(49),Pt(43)
    sec.left_margin=sec.right_margin=Pt(44)
    doc.settings.element.insert_element_before(element('w:embedTrueTypeFonts'),'w:defaultTabStop','w:compat')
    style=doc.styles['Normal']
    style.font.name,style.font.size='Calibri',Pt(11)
    fmt=style.paragraph_format
    fmt.space_before=fmt.space_after=Pt(0)
    fmt.line_spacing=1.0
    records=entries()
    index=0
    for page in PANELS:
        index=panel(doc,page,records,index)
    assert index==603
    embed(doc,TARGET,FONT,FAMILY)
    saved=Document(TARGET)
    assert len(saved.tables)==6
    for page,table in zip(PANELS,saved.tables[::2],strict=True):
        _,_,start,n,_=PANELS[page]
        assert len(table.rows)==27 and len(table.columns)==n+1
        for i,row in enumerate(table.rows[1:],1):
            for cell,(code,_) in zip(row.cells[1:],COLS[start:start+n],strict=True):
                k = 4 if page==94 and i==3 and code in ('12.1','12.2') else i
                value = records.get((page,k,code),'')
                assert cell.text.strip()==value
                refs=cell._tc.xpath('.//w:bookmarkStart')
                assert [r.get(qn('w:name')) for r in refs]==([mark(page,k,code)] if value else [])
    assert len(saved.element.xpath('.//w:bookmarkStart'))==len(saved.element.xpath('.//w:bookmarkEnd'))==603
    print(TARGET,'3 panels, 603 populated cells, 567 distinct positions')


if __name__=='__main__':
    build()

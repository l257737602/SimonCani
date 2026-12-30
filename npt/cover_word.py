"""Reconstruct FIRST, PDF page 1 with editable text and ordinary Arial runs.
Keep evidence coordinates in PDF points, with y measured from the bottom.
"""
from itertools import groupby
from statistics import median
import csv,sqlite3
from zipfile import ZipFile
from pypdf import PdfReader
from plan import Plan,PDFS,WORK
from scan import sha
from print_map import COVER
from word_proof import Document,Pt,element,qn

TARGET=WORK/'SimonCani-Cover.docx'
STYLES={'ArialMT':(False,False),'Arial-ItalicMT':(False,True),
        'Arial-BoldMT':(True,False),'Arial-BoldItalicMT':(True,True)}


def source_lines(plan):
    with sqlite3.connect(WORK/'pages.sqlite') as db:
        db.row_factory=sqlite3.Row
        rows=db.execute('select * from evidence where doc=0 and page=1 order by y desc,x').fetchall()
    assert sorted(r['seq'] for r in rows)==list(range(224))
    assert {r['sid'] for r in rows}==COVER.keys()|{15}
    assert sum(r['sid']==15 for r in rows)==20
    spell={15:' ',**COVER}
    for y,items in groupby(rows,lambda r:r['y']):
        line=list(items)
        face,={r['subset'].split('+')[-1] for r in line}
        em,={r['em'] for r in line}
        assert all(not r['rotated'] and spell[r['sid']]==r['raw'] for r in line)
        assert line[-1]['seq']-line[0]['seq']==len(line)-1
        # Use the printed widths to recover tracking, including the narrow
        # space after the second en dash. Explicit spaces are kept separately.
        gaps=[b['x']-a['x']-plan.shapes[a['sid']]['width']*em/1000 for a,b in zip(line,line[1:])]
        tracking=median(gaps)
        text=''.join(spell[r['sid']] for r in line)
        note=''
        if line[0]['seq']==165:
            j=185-165
            assert text[j:j+2]=='–v' and 3.02<gaps[j]<3.03
            text=text[:j+1]+' '+text[j+1:]
            note='space after 185 from %.3f pt gap'%gaps[j]
        elif line[-1]['seq']==134:
            assert text[-1]==' '
            text=text[:-1]
            note='omit trailing space 134'
        # Match the width of each line, allowing for Word's half-point
        # sizes and twentieth-point spacing. Keep a single editable run.
        size=round(em*2)/2
        last=line[-2] if line[-1]['seq']==134 else line[-1]
        extent=last['x']-line[0]['x']+plan.shapes[last['sid']]['width']*em/1000
        widths={spell[r['sid']]:plan.shapes[r['sid']]['width'] for r in line}
        normal=sum(widths[c] for c in text)*size/1000
        spacing=round(20*(extent-normal)/(len(text)-1))
        assert abs(extent-normal-(len(text)-1)*spacing/20)<.9
        yield line[0]['seq'],line[-1]['seq'],face,line[0]['x'],y,em,round(tracking,3),text,note,spacing


def build():
    plan=Plan()
    assert sha(PDFS[0].read_bytes())==plan.books[0]['sha256']
    media=PdfReader(PDFS[0]).pages[0].mediabox
    width,height=map(float,(media.width,media.height))
    assert (width,height)==(595,842)
    lines=list(source_lines(plan))
    assert [v[0] for v in lines]==[0,7,16,26,61,77,135,165,193,104,128]
    with (WORK/'cover-lines.tsv').open('w',encoding='utf-8-sig',newline='') as fp:
        writer=csv.writer(fp,delimiter='\t',lineterminator='\n')
        writer.writerow('first_seq last_seq face x_pt y_pt size_pt tracking_pt text edit word_spacing_twips'.split())
        writer.writerows(lines)
    doc=Document()
    doc.core_properties.title='Natural Phonetics & Tonetics'
    doc.core_properties.author='Luciano Canepari'
    doc.core_properties.comments='FIRST, PDF 1. Editable cover proof by SimonCani NPT.'
    sec=doc.sections[0]
    sec.page_width=Pt(width)
    sec.page_height=Pt(height)
    sec.left_margin=Pt(lines[0][3])
    sec.top_margin=Pt(60)
    sec.bottom_margin=sec.right_margin=Pt(40)
    normal=doc.styles['Normal']
    normal.font.name='Arial'
    normal.font.size=Pt(12)
    normal.paragraph_format.space_before=normal.paragraph_format.space_after=Pt(0)
    cursor=sec.top_margin.pt
    for number,(start,end,face,x,y,em,tracking,text,edit,spacing) in enumerate(lines,1):
        p=doc.add_paragraph()
        fmt=p.paragraph_format
        size=round(em*2)*.5
        bottom=height-y+.21*size
        leading=min(bottom-cursor,round(1.2*size,2))
        assert leading>=.98*size
        fmt.left_indent=Pt(x-lines[0][3])
        fmt.line_spacing=Pt(leading)
        fmt.space_before=Pt(max(0,bottom-cursor-leading))
        fmt.widow_control=False
        cursor=bottom
        p._p.append(element('w:bookmarkStart',id=number,name='FIRST_1_'+str(start)))
        run=p.add_run(text)
        run.font.name='Arial'
        run.bold,run.italic=STYLES[face]
        prop=run._r.get_or_add_rPr()
        prop.append(element('w:noProof'))
        prop.append(element('w:spacing',val=spacing))
        run.font.size=Pt(size)
        p._p.append(element('w:bookmarkEnd',id=number))
    doc.save(TARGET)
    check=Document(TARGET)
    assert [p.text for p in check.paragraphs]==[line[7] for line in lines]
    assert not check.inline_shapes
    for p,line in zip(check.paragraphs,lines,strict=True):
        run,=p.runs
        assert run.font.name=='Arial' and (run.bold,run.italic)==STYLES[line[2]]
        assert int(run._r.xpath('./w:rPr/w:spacing')[0].get(qn('w:val')))==line[-1]
        assert p._p.xpath('./w:bookmarkStart')[0].get(qn('w:name'))=='FIRST_1_'+str(line[0])
    with ZipFile(TARGET) as z:
        assert z.testzip() is None and not any(n.startswith(('word/media/','word/fonts/')) for n in z.namelist())
    print(TARGET.name,'11 lines, 88 cover forms, 204 non-space paints, four Arial styles OK')


if __name__=='__main__':
    build()

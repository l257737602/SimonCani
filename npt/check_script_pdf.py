"""Verify this project's eight-page PDF proof against the native Word examples.
The local outline renderer writes the CFF specimens into Type 3 PDF fonts.
Other exporters can use different font subtypes and need their own check.
"""
import csv
from docx import Document
from docx.oxml.ns import qn
from pypdf import PdfReader
from print_word import OUT,TARGET


def compact(text):
    # The PDF layout engine may represent a space by a change of origin.
    # Preserve accents, private addresses, case and order.
    return ''.join(text.split())


def check():
    with (OUT/'script-examples.tsv').open(encoding='utf-8-sig') as fp:
        source={'NPT_'+r['example_id'].replace('-','_'):r['word_text']
                for r in csv.DictReader(fp,delimiter='\t')}
    document=Document(TARGET)
    marks=document._element.xpath('.//w:bookmarkStart')
    assert len(source)==len(marks)==180
    assert {b.get(qn('w:name')):b.getnext().text for b in marks}==source
    runs=document._element.xpath('.//w:r[w:rPr/w:rFonts[@w:ascii="SimonCani NPT"]]')
    assert len(runs)==200 and not document.inline_shapes
    pages=PdfReader(TARGET.with_suffix('.pdf')).pages
    pos=total=0
    for page,n in zip(pages,[11,24,10,20,47,43,36,9],strict=True):
        found=[]
        def visit(text,cm,tm,font,size):
            if font and font.get('/Subtype')=='/Type3':
                found.append(compact(text))
        text=page.extract_text(visitor_text=visit)
        expected=''.join(compact(r.text) for r in runs[pos:pos+n])
        assert '\ufffd' not in text and expected==''.join(found),(pos,n)
        pos+=n
        total+=len(expected)
    assert pos==len(runs) and total==550
    print('PDF agrees with 200 DOCX samples, 180 bookmarks and 550 non-space characters.')


if __name__=='__main__':
    check()

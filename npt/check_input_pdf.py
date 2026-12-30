"""Check the copyable content of a separately rendered proof against DOCX and TSV."""
import csv
import re
from docx import Document
from docx.oxml.ns import qn
from pypdf import PdfReader
from input_plan import SELECTED
from input_word import FILE,OUT

def check():
    with (OUT/'input-review.tsv').open(encoding='utf-8-sig') as f:
        direct={int(row['reading_id']):row['word_text'] for row in csv.DictReader(f,delimiter='\t')}
    doc=Document(FILE)
    runs=doc._element.xpath('.//w:r[w:rPr/w:rFonts[@w:ascii="SimonCani NPT"]]')
    pairs=[(int(r.getprevious().get(qn('w:id'))),r.text) for r in runs]
    assert len(pairs)==244 and dict(pairs)==direct and direct.keys()==SELECTED
    pdf=PdfReader(FILE.with_suffix('.pdf'))
    assert len(pdf.pages)==11
    # Check consecutive examples one by one. The printed ID must precede the
    # string on the same line. Do not case-fold, strip marks, or normalize.
    missing=[]
    pos=0
    for page,num in zip(pdf.pages,[20,23,36,15,25,26,33,20,20,17,9],strict=True):
        text=page.extract_text()
        assert '\ufffd' not in text
        cursor=0
        for rid,sample in pairs[pos:pos+num]:
            found=re.search(r'(?<!\d)'+str(rid)+r'(?!\d)[^\n]*?'+re.escape(sample),text[cursor:])
            if not found:missing.append(rid)
            else:cursor+=found.end()
        pos+=num
    assert not missing and pos==244,missing
    print('PDF text agrees with 244 bookmarked DOCX examples and all Word spellings.')

if __name__=='__main__':
    check()

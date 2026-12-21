"""Make a self-contained proof from the saved DOCX and the corresponding FIRST pages."""
from base64 import b64encode
from collections import defaultdict
from contextlib import closing
import csv
from html import escape
from io import BytesIO
import json
from pathlib import Path
import sqlite3

import pypdfium2 as pdfium
from docx.text.run import Run

from transcribe import BASE, LAST, WORK, PDFS, PLATES, BOOK_HASHES, read, sha
from transcribe_word import Document, TARGET, NAME, FONT, qn


def b64(data):
    return b64encode(data).decode('ascii')


def word_lines(doc):
    result = {}
    for number,p in enumerate(doc.paragraphs,1):
        key = None
        for elem in p._p:
            if elem.tag == qn('w:bookmarkStart'):
                key = elem.get(qn('w:name'))
                assert key and key not in result
                result[key] = dict(n=number,text='',html='')
            elif elem.tag == qn('w:bookmarkEnd'):
                key = None
            elif elem.tag == qn('w:r'):
                r = Run(elem,p)
                record = result[key]
                if r.text:
                    classes = []
                    if r.bold:
                        classes.append('bold')
                    if r.italic:
                        classes.append('slant')
                    if r.font.superscript:
                        classes.append('up')
                    if r.font.size and r.font.size.pt <= 11:
                        classes.append('sm')
                    if r.font.name!=NAME:
                        classes.append('cover' if number<=11 else 'other')
                    if elem.xpath('./w:rPr/w14:ligatures[@w14:val="all"]'):
                        classes.append('abbr')
                    text = escape(r.text)
                    record['text'] += r.text
                    if classes:
                        text = '<span class="'+' '.join(classes)+'">'+text+'</span>'
                    record['html'] += text
                else:
                    img, = elem.xpath('.//a:blip')
                    image = doc.part.related_parts[img.get(qn('r:embed'))]
                    record['html'] = '<img alt="Word 插图" src="data:image/png;base64,'+b64(image.blob)+'">'
        assert key is None
    return result


def page_data(doc):
    lines = word_lines(doc)
    by_page = defaultdict(list)
    figures = {'FIRST_%s_%s'%k:v for k,v in PLATES.items()}
    with BASE.with_suffix('.tsv').open(encoding='utf-8-sig',newline='') as f:
        for row in csv.DictReader(f,delimiter='\t'):
            by_page[int(row['pdf_page'])].append(row)
    widths = [s['width']/1000 for s in read(WORK/'shapes.json')]
    data = []
    with closing(sqlite3.connect((WORK/'pages.sqlite').as_uri()+'?mode=ro',uri=True)) as db, \
            pdfium.PdfDocument(str(PDFS[0])) as pdf:
        assert len(pdf)==LAST
        for page in range(1,LAST+1):
            source = pdf[page-1]
            w,h = source.get_size()
            bitmap = source.render(scale=2,grayscale=True)
            stream = BytesIO()
            bitmap.to_pil().save(stream,format='PNG')
            bitmap.close()
            source.close()
            chars = list(db.execute('SELECT seq,x,y,em,sid FROM evidence WHERE doc=0 AND page=? ORDER BY seq',(page,)))
            covered, rows = [], []
            for row in by_page[page]:
                k = row['bookmark']
                items = []
                for pair in row['seq_ranges'].split(','):
                    if pair:
                        a,b = map(int,pair.split('-'))
                        items += chars[a:b+1]
                covered.extend(r[0] for r in items)
                if not k:
                    continue
                r = lines.pop(k)
                assert int(row['docx_paragraph'])==r['n']
                if k in figures:
                    _,(x,y,end,top),label = figures[k]
                    r['fig'] = label
                    r['text'] = row['text']
                else:
                    assert r['text']==row['text'], k
                    x = min(t[1] for t in items)-1
                    end = max(t[1]+widths[t[4]]*t[3] for t in items)+1
                    top = max(t[2]+t[3]*.80 for t in items)
                    y = min(t[2]-t[3]*.25 for t in items)
                r.update(k=k,role=row['role'],reading=row['reading'],edits=row['edits'],
                         box=[round(100*v,4) for v in (x/w,(h-top)/h,(end-x)/w,(top-y)/h)])
                rows.append(r)
            assert sorted(covered)==list(range(len(chars))),page
            data.append(dict(src=b64(stream.getvalue()),rows=rows))
    assert not lines
    return data


def build():
    assert sha(PDFS[0].read_bytes())==BOOK_HASHES[0]
    pages = page_data(Document(TARGET))
    template = Path(__file__).with_suffix('.html').read_text(encoding='utf-8')
    data = json.dumps(pages,ensure_ascii=False,separators=(',',':')).replace('<',r'\u003c')
    out = BASE.with_suffix('.html')
    out.write_text(template.replace('@@FONT@@',b64(FONT.read_bytes())).replace('@@PAGES@@',data),
                   encoding='utf-8')
    print(out,len(pages),'pages,',sum(len(p['rows']) for p in pages),'bookmarks')


if __name__=='__main__':
    build()

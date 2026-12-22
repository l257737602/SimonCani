"""Make a self-contained proof from a saved DOCX and the corresponding source pages."""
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
from docx.text.paragraph import Paragraph

from transcribe import BASE, LAST, WORK, PDFS, PLATES, BOOK_HASHES, read, sha
from transcribe_word import Document, NAME, FONT, qn

CONTENTS = [(1,'封面'),(2,'目录'),(5,'前言'),(11,'第 1 章'),(27,'第 2 章'),
            (45,'第 3 章'),(56,'第 4 章'),(69,'第 5 章'),(73,'第 6 章')]


def b64(data):
    return b64encode(data).decode('ascii')


def word_lines(doc, cover=True, family=NAME):
    result = {}
    for number,node in enumerate(doc.element.body.xpath('.//w:p'),1):
        p = Paragraph(node,doc)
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
                    if r.font.name!=family:
                        classes.append('cover' if cover and number<=11 else 'other')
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


def page_data(doc, base=BASE, last=LAST, plates=PLATES, source_id=0, volume='FIRST', family=NAME):
    lines = word_lines(doc,source_id==0,family)
    by_page = defaultdict(list)
    figures = {f'{volume}_{p}_{i}':v for (p,i),v in plates.items()}
    with base.with_suffix('.tsv').open(encoding='utf-8-sig',newline='') as f:
        for row in csv.DictReader(f,delimiter='\t'):
            by_page[int(row['pdf_page'])].append(row)
    widths = [s['width']/1000 for s in read(WORK/'shapes.json')]
    data = []
    with closing(sqlite3.connect((WORK/'pages.sqlite').as_uri()+'?mode=ro',uri=True)) as db, \
            pdfium.PdfDocument(str(PDFS[source_id])) as pdf:
        assert len(pdf)>=last
        for page in range(1,last+1):
            source = pdf[page-1]
            w,h = source.get_size()
            bitmap = source.render(scale=2,grayscale=True)
            stream = BytesIO()
            bitmap.to_pil().save(stream,format='PNG')
            bitmap.close()
            source.close()
            chars = list(db.execute('SELECT seq,x,y,em,sid FROM evidence WHERE doc=? AND page=? ORDER BY seq',
                                    (source_id,page)))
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
                if row.get('table_row'):
                    r['grid'] = [int(row['table_row']),int(row['table_column'])]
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


def build(base=BASE, last=LAST, plates=PLATES, source_id=0, volume='FIRST', parts=CONTENTS,
          font=FONT, family=NAME):
    assert sha(PDFS[source_id].read_bytes())==BOOK_HASHES[source_id]
    pages = page_data(Document(base.with_suffix('.docx')),base,last,plates,source_id,volume,family)
    template = Path(__file__).with_suffix('.html').read_text(encoding='utf-8')
    data = json.dumps(pages,ensure_ascii=False,separators=(',',':')).replace('<',r'\u003c')
    template = template.replace('@@VOLUME@@',volume).replace('@@PARTS@@',json.dumps(parts,ensure_ascii=False))
    out = base.with_suffix('.html')
    out.write_text(template.replace('@@FONT@@',b64(font.read_bytes())).replace('@@PAGES@@',data),
                   encoding='utf-8')
    print(out,len(pages),'pages,',sum(len(p['rows']) for p in pages),'bookmarks')


if __name__=='__main__':
    import argparse
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--main', action='store_true', help='Use MAIN instead of FIRST')
    if parser.parse_args().main:
        import main_transcribe as main
        import main_forms as forms
        build(main.BASE,main.LAST,main.PLATES,1,'MAIN',main.CHAPTERS,forms.FONT,forms.FAMILY)
    else:
        build()

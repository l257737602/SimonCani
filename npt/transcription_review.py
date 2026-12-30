"""Make a self-contained proof from a saved DOCX and the corresponding source pages."""
from base64 import b64encode
from collections import defaultdict
from contextlib import ExitStack, closing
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
                    if r.font.subscript:
                        classes.append('down')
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


def link_lists(data, db, pdf, widths):
    # Printed lists and drawings occasionally have different numbering.
    # Resolve both ends via the actual painted symbols, including repeated
    # numbers. Highlight the corresponding label(s) on the original page.
    by_position = {}
    for pagedata in data[95:131]:
        for row in pagedata['rows']:
            for a,b in row.pop('_spans'):
                for n in range(a,b+1):
                    by_position[row['page_id'],n] = row
            del row['page_id']
    pairs = set()
    labels = {}
    for name in ('nasals','stops','details'):
        with (WORK.parent/(name+'.tsv')).open(encoding='utf-8-sig') as f:
            for record in csv.DictReader(f,delimiter='\t'):
                page = int(record['figure_page'])
                pos = int(record['list_page']),int(record['list_seq'].split()[0])
                item = by_position[pos]
                assert item['k'] not in pairs
                pairs.add(item['k'])
                seq = list(map(int,record['figure_seq'].split()))
                boxes = []
                if seq:
                    chart = by_position[page,seq[0]]['k']
                    if page not in labels:
                        src = pdf[page-1]
                        w,h = src.get_size()
                        src.close()
                        labels[page] = {n:[round(100*v,4) for v in
                                          ((x-2)/w,(h-y-em*.9)/h,(em*widths[s]+4)/w,em*1.3/h)]
                                        for n,x,y,em,s in db.execute(
                                            'SELECT seq,x,y,em,sid FROM evidence WHERE doc=1 AND page=?',
                                            (page,))}
                    for n in seq:
                        assert by_position[page,n]['k']==chart
                        boxes.append(labels[page][n])
                else:
                    assert record['section']=='10.6.5.2'
                    chart = 'MAIN_123_larynx'
                item['pair'] = dict(chart=chart, boxes=boxes, section=record['section'],
                                    no=record['list_no'], fig=record['figure_no'])
    assert len(pairs)==651


def link_chart(data, figures):
    from main_chart import entries, targets
    records = entries()
    for page in (92,93,94):
        plate, = [r for r in data[page-1]['rows'] if 'fig' in r]
        rect = figures[plate['k']][1]
        plate['matrix'] = list(targets(page,rect,records))
        plate['reading'] = ' | '.join(c['label'] for c in plate['matrix'])
    assert sum(len(r.get('matrix',[])) for p in data for r in p['rows'])==len(records)


def link_readings(db,positions):
    """Match the reviewed examples to actual ink, including nonconsecutive paints."""
    from main_tail import records
    from main_forms import ink_bounds
    total = 0
    for p,seq,ids,kind,label,ref,note in records(db):
        found = [positions[p,int(i)] for i in seq.split()]
        line = found[0][0]
        assert all(r is line for r,_,_,_ in found)
        assert [c[-1] for r,c,w,h in found]==list(map(int,ids.split()))
        boxes = []
        for r,(_,x,y,em,s),w,h in found:
            a,b,c,d = ink_bounds(s)
            unit = em/1000
            box = ((x+a*unit-1)/w,(h-y-d*unit-1)/h,((c-a)*unit+2)/w,((d-b)*unit+2)/h)
            assert all(0<v<1 for v in box)
            boxes.append([round(100*v,4) for v in box])
        line.setdefault('examples',[]).append(dict(ids=ids,boxes=boxes,kind=kind,
                                                    label=label,ref=ref,note=note))
        total += 1
    assert total==966


def page_data(doc, base=BASE, last=LAST, plates=PLATES, source_id=0, volume='FIRST', family=NAME):
    lines = word_lines(doc,source_id==0,family)
    by_page = defaultdict(list)
    figures = {f'{volume}_{p}_{i}':v for (p,i),v in plates.items()}
    with base.with_suffix('.tsv').open(encoding='utf-8-sig',newline='') as f:
        for row in csv.DictReader(f,delimiter='\t'):
            by_page[int(row['pdf_page'])].append(row)
    widths = [s['width']/1000 for s in read(WORK/'shapes.json')]
    data = []
    positions = {}
    with closing(sqlite3.connect((WORK/'pages.sqlite').as_uri()+'?mode=ro',uri=True)) as db, \
            ExitStack() as stack:
        ids = source_id if isinstance(source_id,tuple) else (source_id,)
        pdfs = {i:stack.enter_context(pdfium.PdfDocument(str(PDFS[i]))) for i in ids}
        sources = [(i,j+1) for i in ids for j in range(len(pdfs[i]))]
        assert len(sources)>=last
        if source_id==1 and last==227:
            from main_tail import records
            wanted = {(p,int(n)) for p,seq,*_ in records(db) for n in seq.split()}
        for page in range(1,last+1):
            doc_id,local = sources[page-1]
            pdf = pdfs[doc_id]
            source = pdf[local-1]
            w,h = source.get_size()
            bitmap = source.render(scale=2,grayscale=True)
            stream = BytesIO()
            bitmap.to_pil().save(stream,format='PNG')
            bitmap.close()
            source.close()
            chars = list(db.execute('SELECT seq,x,y,em,sid FROM evidence WHERE doc=? AND page=? ORDER BY seq',
                                    (doc_id,local)))
            covered, rows = [], []
            for row in by_page[page]:
                if len(ids)>1:
                    assert (int(row['source_doc']),int(row['source_page']))==(doc_id,local)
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
                if source_id==1 and last==227 and page>=146:
                    for glyph in items:
                        pos = page,glyph[0]
                        if pos in wanted:
                            positions[pos] = r,glyph,w,h
                if source_id==1 and 96<=page<=131:
                    r.update(page_id=page,_spans=[tuple(map(int,pair.split('-')))
                             for pair in row['seq_ranges'].split(',') if pair])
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
            if len(ids)>1:
                data[-1]['source'] = (f'第 {ids.index(doc_id)+1} 份 PDF · {local} / {len(pdf)}'
                                      f' · 书页 {by_page[page][0]["print_page"]}')
        if source_id==1 and last>=131:
            link_lists(data,db,pdf,widths)
            link_chart(data,figures)
            if last==227:
                link_readings(db,positions)
    assert not lines
    return data


def build(base=BASE, last=LAST, plates=PLATES, source_id=0, volume='FIRST', parts=CONTENTS,
          font=FONT, family=NAME, annotate=None):
    for i in source_id if isinstance(source_id,tuple) else (source_id,):
        assert sha(PDFS[i].read_bytes())==BOOK_HASHES[i]
    pages = page_data(Document(base.with_suffix('.docx')),base,last,plates,source_id,volume,family)
    if annotate:
        annotate(pages)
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

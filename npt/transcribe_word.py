"""Build the editable, reflowable book and the source line register locally."""
from collections import Counter
from itertools import groupby
from io import BytesIO
import csv

import pypdfium2 as pdfium
from PIL import Image, ImageOps
from docx.enum.text import WD_ALIGN_PARAGRAPH as Align
from docx.enum.style import WD_STYLE_TYPE
from docx.shared import RGBColor

from transcribe import (WORK, BASE, LAST, SUPER, ABBREV, PLATES, PDFS, SECTION,
                        transcribe, full, pm)
from word_proof import Document, element, qn, Pt, TTFont, FONT, NAME, embed

TARGET = BASE.with_suffix('.docx')
FALLBACK = 'Times New Roman'
CM = TTFont(FONT).getBestCmap()
ITALIC = (set(pm.ITALIC.values()) | pm.SLANTED.keys() | pm.BOOK.keys() |
          pm.HEADING.keys() | pm.GREEK.keys() | pm.CYR.keys() | SUPER.keys() |
          {144,251,294,306,332,337,348,386,403,404,406,407,411,412,414,440,
           467,471,475,483,485,486,487,488,489,675,685,686,693,694,695,758,
           784,793,796,800,805,812,813,820})
SMALL = pm.SMALLCAPS.keys() | {256,257}


def style_document(doc, volume='FIRST', last=LAST):
    doc.core_properties.comments = f'Editable transcription. {volume}, PDF 1–{last}. SimonCani NPT.'
    settings = doc.settings.element
    for v in settings.xpath('./w:compat/w:compatSetting'):
        if v.get(qn('w:name')) == 'compatibilityMode':
            v.set(qn('w:val'), '15')
    settings.insert_element_before(element('w:embedTrueTypeFonts'),
                                   'w:proofState','w:defaultTabStop','w:compat')
    for kind in ('title','subhead','chapter','entry','book','paragraph','section',
                 'signature','item','caption','plate','notation'):
        sty = doc.styles.add_style('NPT '+kind, WD_STYLE_TYPE.PARAGRAPH)
        sty.base_style = doc.styles['Normal']
        sty.font.name = NAME
        sty.font.size = Pt(13.5)
        sty.font.color.rgb = RGBColor(0,0,0)
        if kind in ('title', 'subhead'):
            sty.element.get_or_add_pPr().append(
                element('w:outlineLvl', val=int(kind=='subhead')))
            sty.quick_style = True
        fmt = sty.paragraph_format
        fmt.widow_control = True
        fmt.space_before = fmt.space_after = Pt(0)
        fmt.left_indent, fmt.right_indent = Pt(6), Pt(36)
        fmt.line_spacing = Pt(16)
        if kind in ('paragraph','section','item'):
            fmt.alignment = Align.JUSTIFY
            fmt.first_line_indent = Pt(14)
            if kind == 'item':
                fmt.left_indent, fmt.first_line_indent = Pt(34), Pt(-20)
            if kind == 'section':
                fmt.space_before = Pt(13)
        if kind in ('title','subhead','book'):
            fmt.keep_with_next = True
        if kind == 'title':
            fmt.page_break_before = True
            fmt.line_spacing = Pt(40)
            fmt.space_after = Pt(42)
            sty.font.size = Pt(29)
        if kind == 'subhead':
            fmt.left_indent = Pt(20)
            fmt.space_before, fmt.space_after = Pt(20), Pt(12)
            fmt.line_spacing = Pt(19)
            sty.font.size = Pt(14)
        if kind == 'signature':
            fmt.left_indent = Pt(20)


def paragraph(doc, lines, previous):
    l = lines[0]
    kind = l.role
    p = doc.add_paragraph(style='NPT '+kind)
    fmt = p.paragraph_format
    size = 13.5
    bold = kind in ('title','subhead')
    if kind == 'title':
        size = 29
        fmt.page_break_before = True
    elif kind == 'plate':
        fmt.alignment = Align.CENTER
        fmt.line_spacing = 1.0
        fmt.space_after = Pt(8)
        fmt.keep_together = True
    elif kind == 'caption':
        size = 11 if l.key in ((71,2502),(75,183)) else 12
        fmt.line_spacing = Pt(15)
        fmt.space_before, fmt.space_after = Pt(9), Pt(2)
        fmt.keep_together = fmt.keep_with_next = True
        if l.key in ((36,29),(38,149),(57,1302),(83,1000)):
            fmt.page_break_before = True
    elif kind == 'notation':
        size = 11.5
        fmt.line_spacing = Pt(14)
        fmt.left_indent = Pt(22)
        fmt.keep_together = True
        fmt.keep_with_next = l.key != (43,3143)
    elif kind == 'subhead':
        size = 14
        fmt.keep_with_next = True
        if l.key in ((12,0),(44,0)):
            fmt.page_break_before = True
    elif kind in ('entry','chapter'):
        chapter = kind == 'chapter'
        size = 12 if chapter else 11.5
        ref = l.text.split('\t')[0]
        stop = 107 if chapter and l.key != (2,0) else 121
        fmt.left_indent = Pt(stop)
        fmt.first_line_indent = Pt(75 - len(ref)*5.2 - stop)
        fmt.tab_stops.add_tab_stop(Pt(stop))
        fmt.right_indent = Pt(22)
        fmt.line_spacing = Pt(13)
        fmt.keep_together = True
        if chapter:
            fmt.space_before = Pt(8 if l.page==2 else 5)
            fmt.keep_with_next = l.page == 2
        if l.key in ((3,0),(4,0)):
            fmt.page_break_before = True
        if l.key == (2,0):
            fmt.space_before = Pt(0)
    elif kind == 'book':
        size = 20 if l.key==(2,15) else 15.5
        fmt.line_spacing = Pt(size+5)
        fmt.left_indent = Pt(121)
        fmt.space_before = Pt(9 if l.key==(2,15) else 0)
        fmt.space_after = Pt(12 if l.key==(2,43) else 0)
    elif kind == 'signature':
        if l.key == (10,2094):
            fmt.space_before = Pt(12)
            fmt.left_indent = Pt(50)
            fmt.line_spacing = Pt(21)
            size = 16
        fmt.keep_with_next = l.key != (10,2169)
    elif l.key == (10,2184):
        fmt.space_before = Pt(14)
    elif l.key == (10,362):
        fmt.keep_with_next = True
    elif previous in ('title','subhead'):
        fmt.space_before = Pt(0)
    if kind in ('section','paragraph') and l.page in (71,72):
        fmt.line_spacing = Pt(15.5)
    if l.key == (81,583):
        fmt.page_break_before = True
    return p, size, bold


def appearance(part):
    s, t = part
    name = NAME if all(c=='\t' or ord(c) in CM for c in t) else FALLBACK
    # Exact italic outlines already carry their slant. The separate run for
    # U+0361 also protects the contrast in §1.16 in other Word readers.
    italic = s in ITALIC and t != chr(0xf0000+s)
    return name, italic, s in SMALL, s in SUPER, s in ABBREV, s == 458


def place_figure(p, line, index):
    _, (left,bottom,right,top), number = PLATES[line.key]
    stream = BytesIO()
    with pdfium.PdfDocument(str(PDFS[0])) as pdf:
        page = pdf[line.page-1]
        if number == '4.2':
            # The title descends below the top edge of the drawings on the
            # right. Omit its four text objects in this in-memory page only.
            objects = [o for o in page.get_objects(filter=[pdfium.raw.FPDF_PAGEOBJ_TEXT])
                       if o.get_bounds()[2] < 296 and 695 < o.get_bounds()[1] < 715]
            assert len(objects)==4
            for obj in objects:
                page.remove_obj(obj)
                obj.close()
        w,h = page.get_size()
        bitmap = page.render(scale=5,crop=(left,bottom,w-right,h-top))
        bitmap.to_pil().save(stream,format='PNG')
        bitmap.close()
        page.close()
    p._p.append(element('w:bookmarkStart',id=index,name=line.mark))
    max_width = {'4.2':420,'4.3':342}.get(number,435)
    picture = p.add_run().add_picture(stream,width=Pt(min(max_width,right-left)))
    picture._inline.docPr.set('name','FIRST '+number)
    description = {'5.2':'Position of the articulators at rest.',
                   '5.3':'Handphones for hearing one’s own pronunciation.'}
    picture._inline.docPr.set('descr',f'FIRST {line.page}, {number}. '+
                              description.get(number,line.reading))
    p._p.append(element('w:bookmarkEnd',id=index))


def write_line(p, line, index, size, bold, format_part=appearance):
    if line.role == 'plate':
        return place_figure(p,line,index)
    p._p.append(element('w:bookmarkStart',id=index,name=line.mark))
    for (font,italic,small,raised,abbr,tie), parts in groupby(line.parts, format_part):
        value = ''.join(t for s,t in parts)
        run = p.add_run(value)
        run.font.name = font
        run.bold = bold
        run.italic = italic
        run.font.size = Pt(round(size * 1.6) / 2 if small else size)
        if raised=='subscript':
            run.font.subscript = True
        elif raised:
            run.font.superscript = True
        props = run._r.get_or_add_rPr()
        for tag in ('eastAsia','cs'):
            props.rFonts.set(qn('w:'+tag),font)
        props.insert_element_before(element('w:noProof'),'w:sz','w:vertAlign')
        # Do not let Word's default ligatures turn the explicit t + tie + esh
        # in FIRST 23 into the monogram that the author is contrasting it with.
        props.append(element('w14:ligatures',val='all' if abbr else 'none'))
    p._p.append(element('w:bookmarkEnd',id=index))


def write_index(paras, headers, base=BASE, cover=True, cells=False, source=None):
    with base.with_suffix('.tsv').open('w',encoding='utf-8-sig',newline='') as f:
        writer = csv.writer(f, delimiter='\t',lineterminator='\n')
        writer.writerow('pdf_page first_seq last_seq bookmark docx_paragraph role text edits reading seq_ranges'.split()
                        + (['table_row','table_column'] if cells else [])
                        + (['source_doc','source_page','print_page'] if source else []))
        if cover:
            with (WORK/'cover-lines.tsv').open(encoding='utf-8-sig') as source:
                for i,row in enumerate(csv.DictReader(source,delimiter='\t'),1):
                    a, b = row['first_seq'], row['last_seq']
                    writer.writerow([1,a,b,'FIRST_1_'+a,i,'cover',row['text'],row['edit'],row['text'],a+'-'+b])
        lines = [l for p in paras for l in p]
        for l in sorted(headers+lines,key=lambda x:(x.page,-x.y)):
            first,last = (l.spans[0][0],l.spans[-1][1]) if l.spans else ('','')
            grid = ([i+1 for i in l.cell] if l.cell else ['','']) if cells else []
            writer.writerow([l.page,first,last,l.mark if l.para else '',l.para or '',
                             l.role,l.text,','.join(l.edits),l.reading,
                             ','.join(f'{a}-{b}' for a,b in l.spans)] + grid
                            + (list(source(l.page)) if source else []))


def verify_book(doc, paras, count):
    """Read back the saved Word file and reconcile its bookmarks and printed examples."""
    paragraphs = doc.paragraphs
    with BASE.with_suffix('.tsv').open(encoding='utf-8-sig',newline='') as f:
        records = list(csv.DictReader(f, delimiter='\t'))
    rows = [r for r in records if r['bookmark']]
    rows.sort(key=lambda r:int(r['docx_paragraph']))
    assert Counter(r['role'] for r in records if not r['bookmark']) == {'header':81,'blank':1}
    assert len(rows) == count == len({r['bookmark'] for r in rows})
    assert [int(r['docx_paragraph']) for r in rows] == [n for n,p in enumerate(paragraphs,1)
        for _ in p._p.xpath('./w:bookmarkStart')]
    starts = doc.element.xpath('.//w:bookmarkStart')
    ends = doc.element.xpath('.//w:bookmarkEnd')
    assert [s.get(qn('w:name')) for s in starts] == [r['bookmark'] for r in rows]
    for tags in (starts,ends):
        assert [int(s.get(qn('w:id'))) for s in tags] == list(range(1,count+1))
    expected = [''] * len(paragraphs)
    for row in rows:
        if row['role'] != 'plate':
            expected[int(row['docx_paragraph'])-1] += row['text']
    assert [p.text for p in paragraphs] == expected
    assert expected[11:] == ['' if p[0].role == 'plate' else full(p) for p in paras]
    faces = '  :-)  ;-)  :\u00a0)  :o)  :-(  :o(  ‹:-(  ›:-('
    assert all('  ' not in t.replace(faces,' ') and 'Ç' not in t for t in expected[11:])
    ranges = [('0',1,11),('1',1,19),('2',1,20),('3.1',1,5),('3.2',1,11),
              ('4.1',1,6),('4.1.7',1,2),('4.1',8,12),('4.2',1,5),('5',1,7),
              ('6',0,0),('6.1',1,4),('6.2',1,4),('6.3',0,7),('6.4',1,4),('6.4.5',1,4)]
    assert [m[1] for t in expected if (m:=SECTION.match(t))] == [
        f'{ch}.{n}' for ch,first,last in ranges for n in range(first,last+1)]
    roles = Counter(p[0].role for p in paras)
    assert (roles['title'],roles['subhead'],roles['caption'],roles['notation']) == (8,20,41,14)
    for i,lines in enumerate(paras):
        if lines[0].role == 'plate':
            number = PLATES[lines[0].key][2]
            assert len(lines)==1
            if number != '§2.12':
                assert paras[i-1][0].role == 'caption'
                assert full(paras[i-1]).startswith('fig '+number+'.')
        if lines[0].role == 'caption':
            following = 'notation' if lines[0].key==(43,3234) else 'plate'
            assert paras[i+1][0].role == following

    # Compare the chapter glyph *at its original position*, including both
    # references in one line on p.31. A literal [Ch] must not trigger dlig.
    with (WORK.parent/'chapter-refs.tsv').open(encoding='utf-8-sig') as f:
        refs = {(int(r['page']),int(r['seq'])):r['printed_reference']
                for r in csv.DictReader(f,delimiter='\t')
                if r['doc']=='0' and int(r['page'])<=LAST}
    abbreviations = Counter()
    by_key = {}
    for lines,p in zip(paras, paragraphs[11:]):
        by_key[lines[0].key] = p.text
        at = 0
        for line in lines:
            source = iter(r['seq'] for r in line.items if r['sid']==333)
            for sid,text in line.parts:
                if sid == 333:
                    ref = refs.pop((line.page,next(source)))
                    assert p.text.startswith(ref,at), (line.key,ref)
                if sid in ABBREV:
                    abbreviations[text] += 1
                at += len(text)
            assert next(source,None) is None
    assert not refs and abbreviations['Ch']==41
    enabled = Counter()
    for p in paragraphs[11:]:
        for run in p.runs:
            if not run.text:
                continue
            if run.font.name == NAME:
                assert all(c=='\t' or ord(c) in CM for c in run.text)
            else:
                assert run.font.name == FALLBACK and set(run.text) <= set('ū⟨∅⟩ọĭùêŭēāǎ\u0300\u0301')
            if run._r.xpath('./w:rPr/w14:ligatures[@w14:val="all"]'):
                enabled[run.text] += 1
    assert enabled == abbreviations
    assert '[a, ɑ, ɐ, ᴀ, ꞛ]' in ''.join(expected)
    variants = by_key[23,675]
    assert variants.index('/ʧ̑/') < variants.index('/ʧ/') < variants.index('/t͡ʃ/')
    assert 'stop-[con]strictive' in by_key[26,467]
    assert 'German- Spanish- or Portuguese' in by_key[32,436]
    assert '§ 5.2-3' in by_key[35,124]
    assert 'fig 10.2-8' in by_key[40,1928]
    assert all(chr(0xf0000+s) in by_key[44,1045] for s in (99,646,647))
    assert 'Latin ōs, ōris' in by_key[48,628] and 'Greek ὀρός' in by_key[48,628]
    assert faces in by_key[53,1099]
    assert '→ /ɔʊ/ → ⟨o⟩' in by_key[54,2380]
    assert 'in (B), the fundamental area' in by_key[57,683]
    assert 'Ch 10-11' in by_key[60,231] and 'Ch 2-13' in by_key[73,2630]
    assert 'Ch 2 of HPr' in by_key[72,378]
    assert 'Füße, Öl, zwölf' in by_key[74,267]
    assert 'mā, má, mǎ, mà' in by_key[87,187]

    # Check the actual images reached through the Word relationships. Any
    # ink touching a crop edge merits inspection against the source page.
    assert len(doc.inline_shapes) == len(PLATES)
    for shape, (key,(_,_,number)) in zip(doc.inline_shapes,PLATES.items()):
        assert shape._inline.docPr.get('descr').startswith(f'FIRST {key[0]}, {number}. ')
        blip = shape._inline.xpath('.//a:blip')[0]
        data = doc.part.related_parts[blip.get(qn('r:embed'))].blob
        with Image.open(BytesIO(data)) as im:
            x,y,a,b = ImageOps.invert(im.convert('L')).getbbox()
            assert min(x,y,im.width-a,im.height-b) > 0, number


def build():
    paras, headers = transcribe()
    cover = WORK/'SimonCani-Cover.docx'
    if not cover.exists() or not (WORK/'cover-lines.tsv').exists():
        from cover_word import build as make_cover
        make_cover()
    doc = Document(cover)
    assert len(doc.paragraphs)==11
    style_document(doc)
    index, previous = 11, None
    for lines in paras:
        p, size, bold = paragraph(doc, lines, previous)
        previous = lines[0].role
        for line in lines:
            index += 1
            write_line(p, line, index, size, bold)
    embed(doc,TARGET)
    write_index(paras, headers)
    check = Document(TARGET)
    verify_book(check, paras, index)
    print(TARGET, len(check.paragraphs), 'paragraphs,', index, 'bookmarks')


if __name__ == '__main__':
    build()

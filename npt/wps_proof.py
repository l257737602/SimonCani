"""Local WPS compatibility copies and repair of WPS PDF text maps.

Run with 'copies' before exporting in WPS, and 'pdf <source.pdf> <proof.pdf>' afterwards.
Existing transcription masters remain the authority for text and bookmarks.
"""
from collections import Counter
from itertools import zip_longest
from io import BytesIO
from pathlib import Path
from unicodedata import normalize
from uuid import UUID
import re
from zipfile import ZipFile, ZIP_DEFLATED

from fontTools.cffLib import CFFFontSet
from fontTools.ttLib import TTFont
from lxml import etree as ET
from pypdf import PdfReader, PdfWriter
from pypdf.generic import NameObject, DecodedStreamObject, DictionaryObject

from transcribe import WORK, ABBREV
from transcribe_word import qn, FONT, NAME
from main_forms import FONT as MAIN_FONT, FAMILY

QA = WORK/'qa'
NAMES = ('NPT-First','NPT-Main','NPT-22')
SHORT = {chr(0xf0000+k):v for k,v in ABBREV.items()}
PRINT = {v:k for k,v in SHORT.items()}
ARC = '\U000f01ca'  # Printed shape 458 in MAIN_3_1339 and MAIN_17_2966.
PLAIN = SHORT | {ARC:'\u0361'}
NS = {k:qn(k+':x')[1:-2] for k in ('w','w14')}
WPS_NAME = 'SimonCani NPT WPS'
WPS_FONT = WORK/'SimonCani-NPT-WPS.otf'
MAP = WORK/'wps-codes.tsv'


def build_face():
    """Alias supplementary glyphs in the BMP for WPS. Keep all original cmap entries."""
    ft = TTFont(MAIN_FONT)
    cm = ft.getBestCmap().copy()
    assert all(cm[c]==v for c,v in TTFont(FONT).getBestCmap().items())
    codes = sorted(c for c in cm if c>65535)
    assert len(codes)==3153
    aliases = {cp:0xea00+i for i,cp in enumerate(codes)}
    assert max(aliases.values())<=0xf8ff and not set(aliases.values()).intersection(cm)
    for sub in ft['cmap'].tables:
        if sub.isUnicode() and sub.format in (4,12):
            sub.cmap.update({b:cm[a] for a,b in aliases.items()})
    psname = WPS_NAME.replace(' ','-')
    for k,v in {1:WPS_NAME,3:'0.190;NPT;'+psname,4:WPS_NAME,6:psname}.items():
        for platform,encoding,lang in ((1,0,0),(3,1,0x409)):
            ft['name'].setName(v,k,platform,encoding,lang)
    cff = ft['CFF '].cff
    cff[0].FamilyName=cff[0].FullName=WPS_NAME
    cff.fontNames=[psname]
    ft.save(WPS_FONT)
    check = TTFont(WPS_FONT)
    assert check.getGlyphOrder()==ft.getGlyphOrder()
    assert check.getBestCmap()==cm|{b:cm[a] for a,b in aliases.items()}
    with MAP.open('w',encoding='utf-8-sig',newline='') as f:
        f.write('NPT\tWPS\tglyph\tabbreviation\n')
        for cp,alias in aliases.items():
            f.write(f'U+{cp:05X}\tU+{alias:04X}\t{cm[cp]}\t{SHORT.get(chr(cp),"")}\n')
    return aliases


def mapping():
    return {int(a[2:],16):int(b[2:],16) for a,b,*_ in (
        s.split('\t') for s in MAP.read_text(encoding='utf-8-sig').splitlines()[1:])}


def obfuscate(data,table):
    mask = UUID(table.find('.//'+qn('w:embedRegular')).get(qn('w:fontKey'))).bytes[::-1]
    result = bytearray(data)
    for j in range(32):
        result[j]^=mask[j%16]
    return bytes(result)


def make_copy(src,target):
    """Materialize only runs explicitly flagged by the transcription as ligatures."""
    assert src.resolve()!=target.resolve()
    with ZipFile(src) as z:
        files = {k:z.read(k) for k in z.namelist()}
    body = ET.fromstring(files['word/document.xml'])
    aliases = mapping()
    count = Counter()
    for run in body.xpath('.//w:r[w:rPr/w14:ligatures[@w14:val="all"]]',namespaces=NS):
        t, = run.findall(qn('w:t'))
        count[t.text]+=1
        t.text = PRINT[t.text]
        run.find('.//'+qn('w14:ligatures')).set(qn('w14:val'),'none')
    if src.stem=='NPT-Main':
        # WPS drops a combining tie when its only base is a space. Retain
        # U+0361 everywhere it actually joins two letters.
        arcs=[]
        for p in body.iter(qn('w:p')):
            mark=None
            previous=''
            for e in p.iter():
                if e.tag==qn('w:bookmarkStart'):
                    mark=e.get(qn('w:name'))
                elif e.tag==qn('w:t') and e.text:
                    if e.text=='\u0361' and previous.endswith('[ '):
                        arcs.append(mark)
                        e.text=ARC
                    previous=e.text
        assert arcs==['MAIN_3_1339','MAIN_17_2966']
    for t in body.iter(qn('w:t')):
        if t.text:
            t.text = t.text.translate(aliases)
    for node in body.iter(qn('w:rFonts')):
        for key,value in node.attrib.items():
            if value in (NAME,FAMILY):
                node.set(key,WPS_NAME)
    table = ET.fromstring(files['word/fontTable.xml'])
    fonts = [n for n in table if n.find(qn('w:embedRegular')) is not None]
    assert len(fonts)==1 and fonts[0].get(qn('w:name')) in (NAME,FAMILY)
    fonts[0].set(qn('w:name'),WPS_NAME)
    files['word/fonts/font1.odttf'] = obfuscate(WPS_FONT.read_bytes(),table)
    for k,node in [('document',body),('fontTable',table)]:
        files['word/'+k+'.xml'] = ET.tostring(node,encoding='UTF-8',xml_declaration=True,standalone=True)
    files['word/styles.xml'] = files['word/styles.xml'].replace(FAMILY.encode(),NAME.encode()).replace(
        NAME.encode(),WPS_NAME.encode())
    with ZipFile(target,'w',ZIP_DEFLATED) as z:
        for name,data in files.items():
            z.writestr(name,data)
    a,b = contents(src),contents(target)
    assert a==b
    print(target.name,dict(count),len(a[1]),'bookmarks')


def contents(path):
    with ZipFile(path) as z:
        body = ET.fromstring(z.read('word/document.xml'))
        table = ET.fromstring(z.read('word/fontTable.xml'))
        compat = any(n.get(qn('w:name'))==WPS_NAME for n in table)
        if compat:
            assert obfuscate(z.read('word/fonts/font1.odttf'),table)==WPS_FONT.read_bytes()
    text = ''.join(t.text or '' for t in body.iter(qn('w:t')))
    if compat:
        text = text.translate({v:k for k,v in mapping().items()})
    marks = [x.get(qn('w:name')) for x in body.iter(qn('w:bookmarkStart'))
             if not x.get(qn('w:name')).startswith('_')]
    return text.translate(str.maketrans(PLAIN if compat else SHORT)),marks


def proof_pages(master,path):
    """Read the WPS print stream. Only remove a verified running head and folio."""
    headers={'NPT-ZH':'中文试译01','NPT-ZH-0-1':'前言与第1章','NPT-ZH-0-5':'前言至第5章',
             'NPT-ZH-0-6':'前言至第6章',**{f'NPT-ZH-{n}':f'第{n}章' for n in (*range(2,15),22)}}
    header=headers.get(master.stem.removesuffix('-EN'))
    label='中英对读' if master.stem.endswith('-EN') else '中文阅读'
    pages=[]
    reader=path if isinstance(path,PdfWriter) else PdfReader(path)
    for num,page in enumerate(reader.pages,1):
        text=''.join(page.extract_text().split())
        if header:
            prefix=f'NATURALPHONETICS&TONETICS/{header}{label}·{num}'
            if not text.startswith(prefix):
                raise ValueError(f'Page {num}: unexpected WPS header or footer')
            text=text[len(prefix):]
        pages.append(text)
    return pages


def audit_plates(master,path):
    """Use the painted images, including pages where text extraction is empty."""
    import pypdfium2 as pf
    import pypdfium2.raw as pdfapi
    with ZipFile(master) as z:
        body=ET.fromstring(z.read('word/document.xml'))
        sizes=[(int(e.get('cx'))/12700,int(e.get('cy'))/12700)
               for e in body.iter(qn('wp:extent'))]
    errors=[]
    with pf.PdfDocument(path) as doc:
        for n,page in enumerate(doc,1):
            width,height=page.get_size()
            for image in page.get_objects(filter=[pdfapi.FPDF_PAGEOBJ_IMAGE]):
                x,y,r,t=image.get_bounds()
                assert 0<=x<r<=width and 0<=y<t<=height,(path,n,x,y,r,t)
                assert len(errors)<len(sizes),('Extra image',n)
                w,h=sizes[len(errors)]
                error=max(abs(w-(r-x)),abs(h-(t-y)))
                assert error<0.2,('Image size or order changed',n,error)
                errors.append(error)
            page.close()
    assert len(errors)==len(sizes),('Missing image',len(errors),len(sizes))
    print(len(sizes),'images in page bounds, maximum size difference',
          round(max(errors,default=0),4),'pt (PDFium)')


def audit_pdf(master,path):
    """Compare PDF extraction in stream order, including PUA, punctuation and case."""
    src=''.join(contents(master)[0].split())
    pages=proof_pages(master,path)
    out=''.join(pages)
    for i,(left,right) in enumerate(zip_longest(src,out)):
        if left!=right:
            offset=0
            page=0
            for page,line in enumerate(pages,1):
                if offset+len(line)>i or page==len(pages):
                    break
                offset+=len(line)
            raise ValueError(f'Page {page}, offset {i-offset}, master {left!a}, PDF {right!a}')
    print(path.name,len(pages),'pages',len(src),'non-whitespace characters verified (pypdf)')
    audit_plates(master,path)
    return pages


def inspect_font(ref):
    """Accept only a known NPT font with the original GIDs preserved by WPS."""
    obj = ref.get_object()
    if obj.get('/Encoding')!='/Identity-H' or '/ToUnicode' not in obj:
        return
    cid = obj['/DescendantFonts'][0].get_object()
    if cid.get('/CIDToGIDMap')!='/Identity':
        return
    desc = cid['/FontDescriptor']
    if '/FontFile2' not in desc:
        return
    raw = desc['/FontFile2'].get_data()
    if not raw.startswith(b'\1\0'):
        return
    cff = CFFFontSet()
    cff.decompile(BytesIO(raw),None)
    for font_path in (FONT,MAIN_FONT,WPS_FONT):
        if not font_path.exists():
            continue
        ft = TTFont(font_path)
        if ft['CFF '].cff.fontNames==cff.fontNames:
            cmap = ft.getBestCmap()
            indices = {ft.getGlyphID(n):cp for cp,n in sorted(cmap.items())}
            glyphs = cff[0].charset
            assert glyphs==ft.getGlyphOrder()[:len(glyphs)]
            return obj,indices,cff[0],(mapping() if font_path==WPS_FONT else {}),cmap
    return


PAIR = re.compile(rb'^<([0-9A-Fa-f]{4})>\s+<([0-9A-Fa-f]+)>',re.M)


def table_diaereses(writer,ref,indices,top,fixes):
    """Restore the four decomposed IPA forms in the §8.30 comparison table only.

    WPS uses the same GIDs for e.g. an orthographic ü and IPA u + U+0308.
    The table has exactly one of each, and no orthographic examples of them.
    Share the original outlines but give that page its own extraction map.
    """
    forms={gid:chr(cp) for gid,cp in indices.items() if chr(cp) in 'äëöü'}
    if len(forms)!=4 or max(forms)>=len(top.charset):
        return
    for page in writer.pages:
        resources=page['/Resources']
        fonts=resources.get('/Font',{})
        if len(fonts)!=1 or next(iter(fonts.values())).idnum!=ref.idnum:
            continue
        data=page.get_contents().get_data()
        if not all(data.count(f'<{gid:04X}>'.encode())==1 for gid in forms):
            continue
        text=''.join(page.extract_text().split())
        if 'canIPAvocoids&correspondentoffIPAsymbols' not in text:
            continue
        font=DictionaryObject(ref.get_object())
        source=font['/ToUnicode'].get_data()
        replaced=set()
        def decompose(m):
            gid=int(m[1],16)
            if gid not in forms:
                return m[0]
            char=forms[gid]
            assert top.charset[gid]==f'uni{ord(char):04X}'
            assert len(top.CharStrings[top.charset[gid]].bytecode)>1
            nfd=normalize('NFD',char)
            original=bytes.fromhex(m[2].decode()).decode('utf-16-be')
            assert original in (char,nfd)
            assert text.count(original)==1 and f'[{original}]' in text
            replaced.add(char)
            return b'<'+m[1]+b'> <'+nfd.encode('utf-16-be').hex().upper().encode()+b'>'
        stream=DecodedStreamObject()
        stream.set_data(PAIR.sub(decompose,source))
        assert replaced==set('äëöü')
        font[NameObject('/ToUnicode')]=writer._add_object(stream.flate_encode())
        local=DictionaryObject(resources)
        local[NameObject('/Font')]=DictionaryObject({next(iter(fonts)):writer._add_object(font)})
        page[NameObject('/Resources')]=local
        fixes['table forms']+=len(replaced)


def repair_pdf(src,dest):
    """Fix orphaned UTF-16 halves and give print-only abbreviations a plain reading.

    Preserve page streams (drawing order, outlines, text and advances) verbatim.
    """
    assert src.resolve()!=dest.resolve()
    pdf = PdfReader(src)
    writer = PdfWriter(clone_from=pdf)
    seen = set()
    fixes = Counter()
    local_maps=[]
    for page in writer.pages:
        # A full-page plate can have no text resources.
        for ref in page['/Resources'].get('/Font',{}).values():
            if ref.idnum in seen:
                continue
            seen.add(ref.idnum)
            info = inspect_font(ref)
            if not info:
                continue
            obj,indices,top,aliases,cmap = info
            data = obj['/ToUnicode'].get_data()
            assert b'beginbfchar' in data and b'beginbfrange' not in data
            def change(m):
                gid = int(m[1],16)
                if not gid:
                    return m[0]
                previous = bytes.fromhex(m[2].decode()).decode('utf-16-be',errors='surrogatepass')
                if gid not in indices:
                    assert not any(0xd800<=ord(c)<=0xdfff for c in previous)
                    return m[0]
                expected = chr(indices[gid])
                # Cyrillic ы and a shape code share a GID. Preserve any real
                # BMP input when the verified font independently confirms it.
                if (len(previous)==1 and ord(previous)<0xe000
                        and cmap.get(ord(previous))==top.charset[gid]):
                    return m[0]
                # MAIN_60_1207: WPS composes a + diaeresis as the actual ä
                # glyph, then only maps it back to 'a'. Restore both codes.
                if expected=='ä' and previous=='a' and top.charset[gid]=='uni00E4':
                    fixes['decomposed']+=1
                    value=normalize('NFD',expected).encode('utf-16-be').hex().upper()
                    return b'<'+m[1]+b'> <'+value.encode()+b'>'
                if ord(expected) in aliases:
                    assert previous in (expected,chr(aliases[ord(expected)]))
                elif not any(0xd800<=ord(c)<=0xdfff for c in previous) and expected not in SHORT:
                    assert expected==previous,(gid,ascii(previous),ascii(expected))
                    return m[0]
                assert ord(expected)>65535
                # A low surrogate can come from an adjacent glyph. Only
                # trust its GID and the verified postscript name in the subset.
                assert aliases or previous==expected or (len(previous)==1 and 0xd800<=ord(previous)<=0xdfff)
                # inspect_font verified the entire charset against the original.
                # The MAIN supplement also uses non-Unicode PostScript names.
                if re.fullmatch(r'u[0-9A-Fa-f]{5,6}',top.charset[gid]):
                    assert int(top.charset[gid][1:],16)==ord(expected)
                assert len(top.CharStrings[top.charset[gid]].bytecode)>1
                result = PLAIN.get(expected,expected)
                kind='abbreviations' if expected in SHORT else 'supplementary'
                fixes['standalone tie' if expected==ARC else kind]+=1
                return b'<'+m[1]+b'> <'+result.encode('utf-16-be').hex().upper().encode()+b'>'
            corrected = PAIR.sub(change,data)
            stream = DecodedStreamObject()
            stream.set_data(corrected)
            obj[NameObject('/ToUnicode')] = writer._add_object(stream.flate_encode())
            if aliases:
                local_maps.append((ref,indices,top))
    for ref,indices,top in local_maps:
        table_diaereses(writer,ref,indices,top,fixes)
    assert fixes, 'No supported WPS maps to repair'
    writer.write(dest)
    proof = PdfReader(dest)
    assert len(proof.pages)==len(pdf.pages)
    for a,b in zip(pdf.pages,proof.pages):
        assert a.get_contents().get_data()==b.get_contents().get_data()
    print(dest,len(pdf.pages),'pages, mappings changed',dict(fixes))


if __name__=='__main__':
    import argparse
    parser = argparse.ArgumentParser(description=__doc__)
    cmd = parser.add_subparsers(dest='action',required=True)
    cmd.add_parser('copies')
    export = cmd.add_parser('pdf')
    export.add_argument('src',type=Path)
    export.add_argument('dest',type=Path)
    audit = cmd.add_parser('audit')
    audit.add_argument('master',type=Path)
    audit.add_argument('pdf',type=Path)
    args = parser.parse_args()
    if args.action=='copies':
        build_face()
        for stem in NAMES:
            make_copy(WORK/(stem+'.docx'),WORK/(stem+'-WPS.docx'))
    elif args.action=='audit':
        audit_pdf(args.master,args.pdf)
    else:
        repair_pdf(args.src,args.dest)

"""Audit LibreOffice's Type 1 subsets and restore NPT text in locally exported proofs."""
from collections import Counter
from pathlib import Path
import re

from docx import Document
from fontTools.pens.recordingPen import RecordingPen
from fontTools.t1Lib import T1Font
from fontTools.ttLib import TTFont
from pypdf import PdfReader, PdfWriter
from pypdf.generic import DecodedStreamObject, DictionaryObject, NameObject

from check_second_proof import compact, index_pages
from wps_proof import WORK, WPS_FONT, WPS_NAME, audit_pdf, proof_pages
from zh_book import body_paragraphs, unalias

# LibreOffice exports the CFF as one or more Type 1 subsets. The byte codes in
# those subsets do NOT match the input glyph indices or WPS's two-byte codes.
PAIR=re.compile(rb'^<([0-9a-fA-F]{2})>\s+<([0-9a-fA-F]{4,})>',re.M)


# Writer can draw these four decomposed vowels as just one precomposed
# outline. Preserve the two input code points for text extraction.
COMPOSED={'a\u0308':'ä','e\u0308':'ë','o\u0308':'ö','u\u0308':'ü'}
VOWEL_MARKS='\u0308\u031c\u031d\u031e\u031f\u0339\u033d'

# LibreOffice renames these legacy CFF names in the Type 1 export. A matching
# name is only a first check. inspect_subset also verifies the actual curves.
RENAMED={
    'NameMe.370':'bad794', 'NameMe.390':'bad802', 'NameMe.402':'bad798',
    'NameMe.416':'bad809', 'NameMe.449':'bad799', 'NameMe.452':'bad797',
    'NameMe.477':'bad823', 'NameMe.518':'bad837', 'NameMe.555':'bad830',
    'NameMe.556':'bad831', 'NameMe.559':'bad845', 'NameMe.560':'bad846',
    'NameMe.574':'bad854', 'NameMe.595':'bad860', 'NameMe.596':'bad861',
    'NameMe.364':'bad792', 'NameMe.425':'bad811', 'NameMe.441':'bad813',
    'NameMe.472.1':'bad821', 'NameMe.476':'bad822', 'NameMe.484':'bad836',
    'NameMe.528':'bad832', 'NameMe.593.1':'bad866', 'NameMe.594.1':'bad867',
    'NameMe.600':'bad840', 'NameMe.601':'bad841', 'NameMe.602':'bad842',
    'NameMe.603':'bad874', 'NameMe.604':'bad875', 'NameMe.608':'bad878', 'NameMe.616.1':'bad886',
}


def page_clusters(writer,page,overrides):
    """Give a table page its own ToUnicode, sharing the original Type 1 data.

    In particular, Glück needs ü, but the symbol u + diaeresis is deliberately
    two code points. They share a glyph, in separate parts of the book.
    """
    resources=DictionaryObject(page['/Resources'])
    fonts=DictionaryObject(resources['/Font'])
    for tag,slots in overrides.items():
        face=DictionaryObject(fonts[tag])
        assert face['/BaseFont'].endswith('+SimonCani-NPT-WPS')
        def replace(m):
            k=int(m[1],16)
            if k not in slots:
                return m[0]
            cluster=slots.pop(k)
            before=bytes.fromhex(m[2].decode()).decode('utf-16-be')
            assert before==COMPOSED[cluster]
            return b'<'+m[1]+b'> <'+cluster.encode('utf-16-be').hex().upper().encode()+b'>'
        stream=DecodedStreamObject()
        stream.set_data(PAIR.sub(replace,face['/ToUnicode'].get_data()))
        assert not slots
        face[NameObject('/ToUnicode')]=writer._add_object(stream.flate_encode())
        fonts[tag]=writer._add_object(face)
    resources[NameObject('/Font')]=fonts
    page[NameObject('/Resources')]=resources


def mark_maps(writer,doc=None):
    """Split known ActualText pairs into per-glyph mappings for readers that ignore BDC."""
    # Do not infer missing marks from the byte codes (e.g. 0x32 in Times).
    # Accept two explicit drawings, or a known composed vowel. The NPT
    # glyph names and paths are checked independently by verify_stream.
    pairs={'ọ̀','ọ́','i̯','u̯','ʧ̑','t͡','k͡','ɡ͡','d̚'}
    pairs.update(base+mark for base in 'aeiouɤʌɛɔɨøœɪʉɘyʏəɶɵɜɞɐɯʊɑɒ' for mark in VOWEL_MARKS)
    # Include only combinations present in the editable SimonCani runs.
    # Its near-identical IPA bases can belong to different Type 1 subsets.
    if doc is not None:
        for p in body_paragraphs(doc):
            # Word may store the tie bar as a run of its own.
            text=''.join(r.text if r.font.name==WPS_NAME else ' ' for r in p.runs)
            pairs.update(re.findall(r'[^\s\u0300-\u036f][\u0300-\u036f]',text))
    corrections={}
    local=[]
    seen=Counter()
    for page in writer.pages:
        if b'/ActualText' not in page.get_contents().get_data():
            continue
        fonts=page['/Resources']['/Font']
        overrides={}
        cluster=None
        active=None
        for args,op in page.get_contents().operations:
            if op==b'BDC' and args[-1].get('/ActualText') in pairs:
                assert cluster is None
                cluster=args[-1]['/ActualText']
                drawn=[]
            elif op==b'Tf':
                tag=args[0]
                active=fonts[tag]
            elif cluster and op in (b'Tj',b'TJ'):
                for string in (args[0] if op==b'TJ' else args):
                    if isinstance(string,(str,bytes)):
                        drawn.extend((active,k) for k in string.original_bytes)
            elif cluster and op==b'EMC':
                if len(drawn)==1 and cluster in COMPOSED:
                    face,k=drawn[0]
                    assert face is fonts[tag]
                    assert overrides.setdefault(tag,{}).setdefault(k,cluster)==cluster
                    seen[cluster]+=1
                    cluster=None
                    continue
                assert len(drawn)==len(cluster)==2,cluster
                name='+TimesNewRomanPS-ItalicMT' if cluster[0]=='ọ' else '+SimonCani-NPT-WPS'
                # A combining mark can land in a later Type 1 subset of the
                # same face. Only map the byte in the subset that painted it.
                for (face,k),c in zip(drawn,cluster):
                    assert face['/BaseFont'].endswith(name)
                    _,slots=corrections.setdefault(face.indirect_reference.idnum,(face,{}))
                    assert slots.setdefault(k,c)==c
                seen[cluster]+=1
                cluster=None
        assert cluster is None
        if overrides:
            local.append((page,overrides))
    for face,slots in corrections.values():
        data=face['/ToUnicode'].get_data()
        known={int(k,16):bytes.fromhex(v.decode()).decode('utf-16-be') for k,v in PAIR.findall(data)}
        extra=[]
        for k,c in slots.items():
            before=known.get(k)
            if before==c:
                continue
            if before is None:
                assert any(c==pair[1] for pair in pairs)
                extra.append(f'<{k:02X}> <{ord(c):04X}>')
            else:
                assert before in pairs and before[0]==c
                known[k]=c
        def update(m):
            value=known[int(m[1],16)].encode('utf-16-be').hex().upper().encode()
            return b'<'+m[1]+b'> <'+value+b'>'
        data=PAIR.sub(update,data)
        if extra:
            assert data.count(b'endcmap')==1
            block='\n'.join([f'{len(extra)} beginbfchar',*extra,'endbfchar',''])
            data=data.replace(b'endcmap',block.encode()+b'endcmap')
        stream=DecodedStreamObject()
        stream.set_data(data)
        face[NameObject('/ToUnicode')]=writer._add_object(stream.flate_encode())
    for page,overrides in local:
        page_clusters(writer,page,overrides)
    if seen:
        print('Per-glyph maps from ActualText',sum(seen.values()),'clusters,',len(seen),'distinct')


def inspect_subset(obj,original):
    assert obj['/Subtype']=='/Type1' and '/Encoding' not in obj
    data=obj['/FontDescriptor']['/FontFile'].get_data()
    assert data.startswith(b'%!FontType1-1.0: SimonCani-NPT-WPS ')
    face=T1Font.__new__(T1Font)
    face.data=data
    face.encoding='ascii'
    face.parse()
    glyphs=face.getGlyphSet()
    cmap=original.getBestCmap()
    paths=original['CFF '].cff[0].CharStrings
    assert original['head'].unitsPerEm==1000
    values={}
    worst=0.
    for slot,value in PAIR.findall(obj['/ToUnicode'].get_data()):
        k=int(slot,16)
        char=bytes.fromhex(value.decode()).decode('utf-16-be')
        assert k not in values
        values[k]=char
        char=COMPOSED.get(char,char)
        assert len(char)==1
        if char.isspace():
            continue
        src=cmap[ord(char)]
        dst=face['Encoding'][k]
        assert dst in (src,RENAMED.get(src)) and dst!='.notdef',(k,char,src,dst)
        a,b=RecordingPen(),RecordingPen()
        paths[src].draw(a)
        glyphs[dst].draw(b)
        assert a.value and len(a.value)==len(b.value),(char,src)
        # LibreOffice quantizes relative Type 1 coordinates in 1/1024 units.
        # Across the 206 points of uniE53C (§9.19) this accumulates to just
        # over .01 units. Verify the exact quantized path in that case.
        previous_src=previous_dst=(0,0)
        exact=True
        error=0.
        for (op,pts),(op2,pts2) in zip(a.value,b.value):
            assert op==op2 and len(pts)==len(pts2)
            for u,v in zip(pts,pts2):
                for axis in (0,1):
                    step=round((u[axis]-previous_src[axis])*1024)
                    exact &= (v[axis]-previous_dst[axis])*1024==step
                    error=max(error,abs(u[axis]-v[axis]))
                previous_src,previous_dst=u,v
        if src=='uniE53C':
            assert exact and error<0.011,(src,error)
        else:
            assert error<0.01,(src,error)
        worst=max(worst,error)
    assert len(values)==obj['/LastChar']
    return values,worst


def verify_stream(doc,writer):
    expected=compact(''.join(r.text for p in body_paragraphs(doc) for r in p.runs if r.font.name==WPS_NAME))
    original=TTFont(WPS_FONT)
    subsets={}
    drawn=[]
    max_error=0.
    for page in writer.pages:
        fonts=page['/Resources']['/Font']
        for ref in fonts.values():
            obj=ref.get_object()
            if obj['/BaseFont'].endswith('+SimonCani-NPT-WPS') and ref.idnum not in subsets:
                values,worst=inspect_subset(obj,original)
                max_error=max(max_error,worst)
                subsets[ref.idnum]=(obj,values)
        active=None
        for args,op in page.get_contents().operations:
            if op==b'BT':
                active=None
            elif op==b'Tf':
                active=fonts.raw_get(args[0]).idnum
            elif op in (b'Tj',b'TJ'):
                assert active is not None
                if active in subsets:
                    for string in (args[0] if op==b'TJ' else args):
                        if isinstance(string,(str,bytes)):
                            drawn.extend(subsets[active][1][i] for i in string.original_bytes)
            elif op in (b"'",b'"'):
                raise ValueError('Unexpected text operator')
    assert subsets and compact(''.join(drawn))==expected
    painted=[COMPOSED.get(c,c) for c in drawn if not c.isspace()]
    print(len(painted),'non-space SimonCani glyphs,',len(set(painted)),'forms, maximum error',
          round(max_error,6),'per 1000 units')
    return [obj for obj,values in subsets.values()]


def check_figures(items,stem,locate):
    """Confirm that each illustrated caption and its full note stay with the drawing."""
    import pypdfium2 as pf
    import pypdfium2.raw as raw
    path=WORK/(stem+'-proof.pdf')
    pages=proof_pages(WORK/(stem+'.docx'),path)
    positions=[]
    with pf.PdfDocument(path) as pdf:
        for num,page in enumerate(pdf,1):
            positions.extend(num for obj in page.get_objects(filter=[raw.FPDF_PAGEOBJ_IMAGE]))
            page.close()
    assert positions and len(positions)==sum(len(x.images) for x in items)
    for num,x in zip(positions,(x for x in items for _ in x.images),strict=True):
        assert locate('ZH_'+x.mark)==str(num),x.key
        if stem.endswith('-EN'):
            assert locate('EN_'+x.mark)==str(num),x.key
        assert compact(x.figure['译注']) in pages[num-1],x.key
    print('Figures with captions and notes on pages',positions)


def proof(directory,stem):
    master=WORK/(stem+'.docx')
    src=Path(directory)/(stem+'.pdf')
    dest=WORK/(stem+'-proof.pdf')
    assert src.resolve()!=dest.resolve()
    doc=Document(master)
    pdf=PdfReader(src)
    assert 'LibreOffice' in pdf.metadata.producer
    writer=PdfWriter(clone_from=pdf)
    mark_maps(writer,doc)
    raw=proof_pages(master,writer)
    assert compact(''.join(p.text for p in body_paragraphs(doc)))==''.join(raw),stem
    fonts=verify_stream(doc,writer)
    reverse=unalias()
    changes=Counter()

    def restore(m):
        v=bytes.fromhex(m[2].decode()).decode('utf-16-be')
        restored=v.translate(reverse)
        if restored==v:
            return m[0]
        changes['abbreviation' if len(restored)>1 else 'supplementary']+=1
        return b'<'+m[1]+b'> <'+restored.encode('utf-16-be').hex().upper().encode()+b'>'

    for font in fonts:
        stream=DecodedStreamObject()
        stream.set_data(PAIR.sub(restore,font['/ToUnicode'].get_data()))
        font[NameObject('/ToUnicode')]=writer._add_object(stream.flate_encode())
    temp=Path(directory)/(stem+'-checked.pdf')
    writer.write(temp)
    pages=audit_pdf(master,temp)
    out=PdfReader(temp)
    assert len(out.pages)==len(pdf.pages)
    for a,b in zip(out.pages,pdf.pages):
        assert a.get_contents().get_data()==b.get_contents().get_data()
    locate=index_pages(doc,pages,reverse)
    temp.replace(dest)
    print(dest.name,dict(changes),'ToUnicode entries restored')
    return locate

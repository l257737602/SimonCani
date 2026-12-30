"""Change Chinese type in an existing WPS or Writer proof without reflowing it.

Old line breaks, page references, marked content and SimonCani PDF glyph codes
are retained. Only mapped Chinese text switches to the embedded CFF subset.
"""
from functools import lru_cache
from hashlib import sha256
from io import BytesIO
from pathlib import Path
import argparse

from fontTools import subset
from fontTools.ttLib import TTFont
from pypdf import PdfReader, PdfWriter
from pypdf._cmap import get_encoding
from pypdf.generic import (ArrayObject, ByteStringObject, DecodedStreamObject,
                           DictionaryObject, NameObject, NumberObject, FloatObject,
                           TextStringObject)
from zh_font import EAST, PUNCT, POSTSCRIPT, font, font_bytes

CJK_FACES={'SimSun','MicrosoftYaHei','MicrosoftYaHei-Bold','GenSenRounded2TW-M'}
TAG=NameObject('/ChillRoundM')
N=NameObject
S=NumberObject


def dictionary(**values):
    return DictionaryObject({N('/'+k):v for k,v in values.items()})


def stream(writer,data,**values):
    obj=DecodedStreamObject()
    obj.set_data(data)
    obj=obj.flate_encode()
    obj.update(dictionary(**values))
    return writer._add_object(obj)


def to_unicode(chars):
    lines=['/CIDInit /ProcSet findresource begin','12 dict begin','begincmap',
           '/CIDSystemInfo << /Registry (Adobe) /Ordering (UCS) /Supplement 0 >> def',
           '/CMapName /Adobe-Identity-UCS def','/CMapType 2 def',
           '1 begincodespacerange','<0000> <FFFF>','endcodespacerange']
    items=sorted(chars.items())
    for i in range(0,len(items),100):
        chunk=items[i:i+100]
        lines.append(f'{len(chunk)} beginbfchar')
        lines.extend(f'<{gid:04X}> <{char.encode("utf-16-be").hex().upper()}>' for gid,char in chunk)
        lines.append('endbfchar')
    lines.extend(['endcmap','CMapName currentdict /CMap defineresource pop','end','end',''])
    return '\n'.join(lines).encode('ascii')


@lru_cache(maxsize=16)
def cff_subset(chars):
    # This particular CID-keyed source uses the same integer for GID and CID.
    # Keep both stable through subsetting, including sparse high punctuation.
    ft=TTFont(BytesIO(font_bytes()),recalcTimestamp=False)
    label=''.join(chr(65+n%26) for n in sha256(chars.encode()).digest()[:6])+'+'+POSTSCRIPT
    opts=subset.Options(retain_gids=True,layout_features=[],glyph_names=True)
    sub=subset.Subsetter(options=opts)
    sub.populate(text=chars)
    sub.subset(ft)
    cff=ft['CFF '].cff
    assert cff[0].ROS==('Adobe','Identity',0)
    cff.fontNames=[label]
    for char in chars:
        g=font().getBestCmap()[ord(char)]
        assert ft.getGlyphID(g)==font().getGlyphID(g)==int(g[3:])
    return label,ft.getTableData('CFF ')


def add_font(writer,chars):
    label,data=cff_subset(''.join(sorted(chars.values())))
    base=N('/'+label)
    ft=font()
    h=ft['hhea']
    bounds=ft['CFF '].cff[0].FontBBox
    desc=dictionary(Type=N('/FontDescriptor'),FontName=base,Flags=S(4),
                    FontBBox=ArrayObject(map(S,bounds)),ItalicAngle=S(0),
                    Ascent=S(h.ascent),Descent=S(h.descent),CapHeight=S(ft['OS/2'].sCapHeight),
                    StemV=S(80),FontFile3=stream(writer,data,Subtype=N('/CIDFontType0C')))
    info=dictionary(Registry=TextStringObject('Adobe'),Ordering=TextStringObject('Identity'),Supplement=S(0))
    widths=ArrayObject()
    for gid in sorted(chars):
        width=ft['hmtx'][ft.getGlyphName(gid)][0]
        if width!=1000:
            widths.extend([S(gid),ArrayObject([S(width)])])
    child=dictionary(Type=N('/Font'),Subtype=N('/CIDFontType0'),BaseFont=base,CIDSystemInfo=info,
                     DW=S(1000),W=widths,FontDescriptor=writer._add_object(desc))
    parent=dictionary(Type=N('/Font'),Subtype=N('/Type0'),BaseFont=base,Encoding=N('/Identity-H'),
                      DescendantFonts=ArrayObject([writer._add_object(child)]),
                      ToUnicode=stream(writer,to_unicode(chars)))
    return writer._add_object(parent)


def source_face(obj):
    name=str(obj.get('/BaseFont','')).split('+')[-1]
    if name not in CJK_FACES:
        return None
    if obj['/Subtype']=='/Type0':
        assert obj['/Encoding']=='/Identity-H'
        step=2
        desc=obj['/DescendantFonts'][0].get_object()
        widths={}
        it=iter(desc['/W'])
        for start in it:
            v=next(it)
            if isinstance(v,int):
                widths.update(dict.fromkeys(range(start,v+1),next(it)))
            else:
                widths.update(enumerate(v,start))
    else:
        step=1
        widths=dict(enumerate(obj['/Widths'],obj['/FirstChar']))
    convert={}
    ft=font()
    cmap=ft.getBestCmap()
    for code,c in get_encoding(obj)[1].items():
        if len(c)==1 and (EAST.fullmatch(c) or c in PUNCT):
            key=ord(code)
            g=cmap[ord(c)]
            gid=ft.getGlyphID(g)
            convert[key.to_bytes(step,'big')]=(gid,c,widths.get(key,1000)-ft['hmtx'][g][0])
    return step,convert


def rewrite(page,cache,chars):
    fonts=page['/Resources']['/Font']
    assert TAG not in fonts
    faces={}
    for tag,ref in fonts.items():
        if ref.idnum not in cache:
            cache[ref.idnum]=source_face(ref.get_object())
        if cache[ref.idnum]:
            faces[tag]=cache[ref.idnum]
    src=page.get_contents()
    ops=[]
    active=printed=size=None
    stack=[]
    count=0
    for args,op in src.operations:
        if op==b'Tf':
            active,size=args
            printed=active
        elif op==b'q':
            stack.append((active,printed,size))
        elif op==b'Q':
            active,printed,size=stack.pop()
        elif op in (b"'",b'"'):
            raise ValueError('Unexpected quote operator')
        if op not in (b'Tj',b'TJ'):
            ops.append((args,op))
            continue
        text=args[0] if op==b'TJ' else args
        # Serialize the original PDF bytes even if pypdf decoded a string
        # coincidentally beginning with a Unicode byte-order marker.
        if active not in faces:
            assert active==printed
            data=[ByteStringObject(x.original_bytes) if isinstance(x,(bytes,str)) else x for x in text]
            ops.append(([ArrayObject(data)] if op==b'TJ' else data,op))
            continue
        step,convert=faces[active]
        groups=[]
        def append(tag,value):
            if not groups or groups[-1][0]!=tag:
                groups.append((tag,[]))
            group=groups[-1][1]
            if isinstance(value,bytes) and group and isinstance(group[-1],bytes):
                group[-1]+=value
            else:
                group.append(value)
        for token in text:
            if not isinstance(token,(str,bytes)):
                append(groups[-1][0] if groups else active,token)
                continue
            raw=token.original_bytes
            assert len(raw)%step==0
            for n in range(0,len(raw),step):
                value=raw[n:n+step]
                if value not in convert:
                    append(active,value)
                    continue
                gid,c,delta=convert[value]
                assert chars.setdefault(gid,c)==c
                count+=1
                # Full-width cells stay at their exact positions. Center
                # narrower quotation marks within the original advance.
                if delta:
                    append(TAG,FloatObject(-delta/2))
                append(TAG,gid.to_bytes(2,'big'))
                if delta:
                    append(TAG,FloatObject(-delta/2))
        for target,group in groups:
            if target!=printed:
                ops.append(([target,size],b'Tf'))
                printed=target
            values=ArrayObject(ByteStringObject(x) if isinstance(x,bytes) else x for x in group)
            if len(values)==1 and isinstance(values[0],bytes):
                ops.append(([values[0]],b'Tj'))
            else:
                ops.append(([values],b'TJ'))
    assert not stack
    if count:
        src.operations=ops
        assert src.get_data()  # Materialize the edited operation list before compression.
        page.replace_contents(src.flate_encode())
    return count


def apply_pdf(source,dest):
    pdf=PdfReader(source)
    writer=PdfWriter(clone_from=pdf)
    chars={}
    cache={}
    counts=[rewrite(page,cache,chars) for page in writer.pages]
    assert chars
    face=add_font(writer,chars)
    for page,num in zip(writer.pages,counts,strict=True):
        if num:
            page['/Resources']['/Font'][TAG]=face
    tmp=dest.with_suffix('.chill.tmp')
    writer.write(tmp)
    checked=PdfReader(tmp)
    assert len(pdf.pages)==len(checked.pages)
    for num,(a,b) in enumerate(zip(pdf.pages,checked.pages,strict=True),1):
        old=''.join(a.extract_text().split())
        new=''.join(b.extract_text().split())
        assert old==new,(source.name,num,len(old),len(new))
        assert a.mediabox==b.mediabox and len(a.get('/Annots',[]))==len(b.get('/Annots',[]))
    check_pdf(tmp)
    tmp.replace(dest)
    return len(counts),sum(counts),len(chars)


def check_pdf(path):
    """Check each visible Han character and CJK punctuation mark at its point of use.

    Font lists alone are insufficient. A Latin word can legitimately still
    reference one of the original faces in a mixed-language paragraph.
    """
    import ctypes
    import pypdfium2 as pf
    import pypdfium2.raw as raw
    buf=ctypes.create_string_buffer(256)
    seen=0
    with pf.PdfDocument(path) as pdf:
        for num,page in enumerate(pdf,1):
            text=page.get_textpage()
            for i in range(text.count_chars()):
                c=chr(raw.FPDFText_GetUnicode(text,i))
                if c.isspace() or not EAST.fullmatch(c):
                    continue
                size=raw.FPDFText_GetFontInfo(text,i,buf,len(buf),None)
                if not 0<size<=len(buf) or buf.value.split(b'+')[-1]!=POSTSCRIPT.encode():
                    raise ValueError((path.name,num,c,buf.value))
                seen+=1
            text.close()
            page.close()
        assert seen
        return len(pdf),seen


if __name__=='__main__':
    cli=argparse.ArgumentParser(description=__doc__)
    cli.add_argument('--input',type=Path,help='Folder of pre-migration NPT-ZH PDFs, left intact')
    cli.add_argument('--output',type=Path,help='Separate destination for converted copies')
    args=cli.parse_args()
    if args.input or args.output:
        if not (args.input and args.output) or args.input.resolve()==args.output.resolve():
            cli.error('Set both --input and --output to different directories')
        args.output.mkdir(parents=True,exist_ok=True)
        for source in sorted(args.input.glob('NPT-ZH*.pdf')):
            target=args.output/source.name
            if target.exists():
                raise FileExistsError(target)
            print(target.name,*apply_pdf(source,target))
    else:
        from zh_font import check_docx
        work=Path(__file__).parent/'work'
        for doc in sorted(work.glob('NPT-ZH*.docx')):
            print(doc.name,check_docx(doc))
        for pdf in sorted(work.glob('NPT-ZH*.pdf')):
            print(pdf.name,*check_pdf(pdf))

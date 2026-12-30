"""Apply the first cross-chapter terminology review to existing local drafts/proofs.

Work under work/qa. A separate invocation publishes only validated changes
whose input and output hashes still match. Never modify the English masters.
"""
from collections import Counter
from hashlib import sha256
from html import escape
from pathlib import Path
from zipfile import ZipFile
import argparse
import csv
import json
import re
import shutil

from docx.oxml.ns import qn
from lxml import etree as ET
from pypdf import PdfReader, PdfWriter
from pypdf._cmap import get_encoding
from pypdf.generic import ArrayObject, ByteStringObject, NameObject

from zh_font import POSTSCRIPT, check_docx, font
from zh_pdf_font import add_font, check_pdf

BASE=Path(__file__).resolve().parent
WORK=BASE/'work'
REVIEW=WORK/'qa'/'review-01'
BEFORE=WORK/'qa'/'before-review'
TERMS=BASE/'zh-terms.tsv'
VOLUMES=['0-1',*map(str, range(2,15)),'22']
RULES=[
    ('说话时，一个目标紧接着一个目标','语流中，一个目标紧接着一个目标'),
    ('语链','语流'), ('协同发音','协同构音'), ('发音部位','构音部位'),
    ('发音方式','构音方式'), ('发音位置','构音位置'),
    ('发音器官的大小','发声器官的大小'), ('发音器官','构音器官'),
    ('声带开始振动','声襞开始振动'), ('又使声带振动','又使声襞振动'),
    ('首节沿用试译中的“声带”，后文也称“声襞”。','本章所采用的术语“声襞”，通常也称“声带”。'),
    ('狭音的条件变体','狭音类条件音素'), ('近音的种种条件变体','各种近音类条件音素'),
]
HAN=re.compile(r'[\u3400-\u9fff]')
for old,new in RULES:
    assert len(old)==len(new) and all(a==b or HAN.fullmatch(a) and HAN.fullmatch(b)
                                      for a,b in zip(old,new)),(old,new)


def revise(text):
    for old,new in RULES:
        text=text.replace(old,new)
    return text


def glossary(text):
    text=text.replace('speech chain\t语流\t3.2.6–3.2.7\t指连贯说话时的音序，要考察词与词如何衔接。',
        'speech chain\t语流\t3.2.6–3.2.7、11.2、12.9、13.2、13.31、14.2\t连贯说话时一个音接着一个音，词与词之间也未必有停顿。')
    text=text.replace('speech chain\t语链\t11.2\t实际话语中一个音接一个音，词与词之间也未必有停顿。',
        'articulator\t构音器官\t2.13、2.16、11.2\t参与构音的器官。以舌尖和齿龈为例，前者能活动，后者相对固定。')
    text=text.replace('coarticulation\t协同发音\t12.1\t几个音段的发音动作相互配合、影响。',
        'coarticulation\t协同构音\t1.13、6.2.3、7.3、7.19、8.7、12.1\t前后音段的构音动作在时间上有所重叠，彼此影响。')
    return revise(text)


def word(src,dest):
    with ZipFile(src) as z:
        root=ET.fromstring(z.read('word/document.xml'))
        changed=0
        for p in root.iter(qn('w:p')):
            nodes=list(p.iter(qn('w:t')))
            text=''.join(n.text or '' for n in nodes)
            new=revise(text)
            if text==new:
                continue
            pos=0
            for n in nodes:
                end=pos+len(n.text or '')
                if text[pos:end]!=new[pos:end]:
                    n.text=new[pos:end]
                pos=end
            changed+=1
        if not changed:
            return
        with ZipFile(dest,'w') as out:
            for item in z.infolist():
                out.writestr(item,ET.tostring(root,encoding='UTF-8',xml_declaration=True,standalone=True)
                             if item.filename=='word/document.xml' else z.read(item))
    check_docx(dest)


def replace_page(page,old,new,extra,changes,cache):
    """Keep original advance widths, marked content and all non-Han bytes."""
    fonts=page['/Resources']['/Font']
    faces={}
    for tag,ref in fonts.items():
        obj=ref.get_object()
        if not str(obj.get('/BaseFont','')).endswith(POSTSCRIPT):
            continue
        if ref.idnum not in cache:
            cache[ref.idnum]=(2 if obj['/Subtype']=='/Type0' else 1,get_encoding(obj)[1])
        faces[tag]=cache[ref.idnum]
    expected=HAN.findall(old)
    updated=HAN.findall(new)
    assert len(expected)==len(updated)
    src=page.get_contents()
    ops=[]
    active=size=None
    stack=[]
    pos=0
    ft=font()
    cmap=ft.getBestCmap()
    for args,op in src.operations:
        if op==b'Tf':
            active,size=args
        elif op==b'q':
            stack.append((active,size))
        elif op==b'Q':
            active,size=stack.pop()
        assert op not in (b"'",b'"')
        if op not in (b'Tj',b'TJ'):
            ops.append((args,op))
            continue
        seq=args[0] if op==b'TJ' else args
        runs=[]
        def push(tag,value):
            if not runs or tag!=runs[-1][0]:
                runs.append((tag,[]))
            values=runs[-1][1]
            if isinstance(value,bytes) and values and isinstance(values[-1],bytes):
                values[-1]+=value
            else:
                values.append(value)
        for token in seq:
            if not isinstance(token,(str,bytes)):
                push(active,token)
                continue
            raw=token.original_bytes
            if active not in faces or not raw:
                push(active,raw)
                continue
            step,encoding=faces[active]
            assert not len(raw)%step
            for i in range(0,len(raw),step):
                code=raw[i:i+step]
                c=encoding.get(chr(int.from_bytes(code,'big')),'')
                if HAN.fullmatch(c):
                    assert expected[pos]==c,(pos,expected[pos],c)
                    target=updated[pos]
                    pos+=1
                    if target!=c:
                        g=cmap[ord(target)]
                        assert ft['hmtx'][g][0]==ft['hmtx'][cmap[ord(c)]][0]==1000
                        gid=ft.getGlyphID(g)
                        changes[gid]=target
                        push(extra,gid.to_bytes(2,'big'))
                        continue
                push(active,code)
        for face,group in runs:
            if face!=active:
                ops.append(([face,size],b'Tf'))
            ops.append(([ArrayObject(ByteStringObject(x) if isinstance(x,bytes) else x for x in group)],b'TJ'))
            if face!=active:
                ops.append(([active,size],b'Tf'))
    assert pos==len(expected) and not stack,(pos,len(expected))
    src.operations=ops
    assert src.get_data()
    page.replace_contents(src.flate_encode())


def proof(src,dest):
    pdf=PdfReader(src)
    compact=lambda p: ''.join(p.extract_text().split())
    texts=list(map(compact,pdf.pages))
    text=''.join(texts)
    new=revise(text)
    if new==text:
        return
    writer=PdfWriter(clone_from=pdf)
    changes={}
    cache={}
    pos=0
    changed=[]
    extra=NameObject('/ChillReview')
    for i,old in enumerate(texts):
        revised=new[pos:pos+len(old)]
        pos+=len(old)
        if old!=revised:
            replace_page(writer.pages[i],old,revised,extra,changes,cache)
            changed.append(i)
            texts[i]=revised
    face=add_font(writer,changes)
    for i in changed:
        writer.pages[i]['/Resources']['/Font'][extra]=face
    writer.write(dest)
    pages=PdfReader(dest).pages
    assert len(texts)==len(pages)
    for i,p in enumerate(pages):
        assert compact(p)==texts[i],(src.name,i)
        assert p.mediabox==pdf.pages[i].mediabox
        assert len(p.get('/Annots',[]))==len(pdf.pages[i].get('/Annots',[]))
    check_pdf(dest)


def digest(path):
    return sha256(path.read_bytes()).hexdigest()


def stages(part):
    if part=='pdf':
        return sorted(p for p in WORK.glob('NPT-ZH*.pdf') if 'Book' not in p.name)
    paths=[TERMS]
    for pattern in ('zh-*.txt','zh-*-notes.tsv','zh-*-figures.tsv','NPT-ZH*-aligned.tsv',
                    'NPT-ZH*.docx','NPT-ZH*.html'):
        paths.extend(sorted(p for p in WORK.glob(pattern) if 'Book' not in p.name))
    return paths


def stage(part):
    REVIEW.mkdir(parents=True,exist_ok=True)
    BEFORE.mkdir(parents=True,exist_ok=True)
    terms=glossary(TERMS.read_text(encoding='utf8'))
    rows=list(csv.reader(terms.splitlines(),delimiter='\t'))[1:]
    assert len(rows)==len({r[0].casefold() for r in rows}) and all(len(r)==4 for r in rows)
    body='<tbody>'+''.join('<tr>'+''.join('<td>'+escape(v)+'</td>' for v in t)+'</tr>' for t in rows)+'</tbody>'
    manifest={}
    log=REVIEW/(part+'.json')
    if log.exists():
        log.unlink()
    for src in stages(part):
        dest=REVIEW/src.name
        prior=digest(src)
        if not (BEFORE/src.name).exists():
            shutil.copy2(src,BEFORE/src.name)
        if dest.exists():
            dest.unlink()
        if src.suffix=='.pdf':
            print('check',src.name)
            proof(src,dest)
        elif src.suffix=='.docx':
            word(src,dest)
        else:
            text=src.read_bytes().decode('utf8')
            if src==TERMS:
                revised=terms
            elif src.suffix=='.html':
                assert text.count('<tbody>')==text.count('</tbody>')==1
                pre,tail=text.split('<tbody>')
                revised=revise(pre)+body+revise(tail.split('</tbody>')[1])
                revised=re.sub(r'(术语表收录 |id="hits" aria-live="polite">)\d+ 条',
                    lambda m:m[1]+str(len(rows))+' 条',revised)
            else:
                revised=revise(text)
            if text!=revised:
                dest.write_bytes(revised.encode('utf8'))
        if dest.exists():
            manifest[src.name]=(prior,digest(dest))
    log.write_text(json.dumps(manifest,indent=2),encoding='utf8')
    print(part,len(manifest),'revised')


def publish(part):
    changes=json.loads((REVIEW/(part+'.json')).read_text(encoding='utf8'))
    for name,(old,new) in changes.items():
        target=TERMS if name==TERMS.name else WORK/name
        assert digest(target) in (old,new) and digest(REVIEW/name)==new,name
        assert digest(BEFORE/name)==old,name
    for name,(old,new) in changes.items():
        target=TERMS if name==TERMS.name else WORK/name
        tmp=target.with_suffix(target.suffix+'.reviewing')
        shutil.copy2(REVIEW/name,tmp)
        tmp.replace(target)
    print('published',len(changes))


if __name__=='__main__':
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument('part',choices=['text','pdf'])
    parser.add_argument('--publish',action='store_true')
    args=parser.parse_args()
    (publish if args.publish else stage)(args.part)

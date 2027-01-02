"""Apply the first cross-chapter terminology review to existing local drafts/proofs.

Work under work/qa. A separate invocation publishes only validated changes
whose input and output hashes still match. Never modify the English masters.
"""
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
from pypdf.generic import ArrayObject, ByteStringObject, NameObject, TextStringObject

from zh_font import POSTSCRIPT, check_docx, font
from zh_pdf_font import add_font, check_pdf

BASE=Path(__file__).resolve().parent
WORK=BASE/'work'
REVIEW=WORK/'qa'/'review-01'
BEFORE=WORK/'qa'/'before-review'
SECOND_REVIEW=WORK/'qa'/'review-02.json'
THIRD_REVIEW=WORK/'qa'/'review-03.json'
FOURTH_REVIEW=WORK/'qa'/'review-04.json'
FIFTH_REVIEW=WORK/'qa'/'review-05.json'
SIXTH_REVIEW=WORK/'qa'/'review-06.json'
SEVENTH_REVIEW=WORK/'qa'/'review-07.json'
EIGHTH_REVIEW=WORK/'qa'/'review-08.json'
NINTH_REVIEW=WORK/'qa'/'review-09.json'
TENTH_REVIEW=WORK/'qa'/'review-10.json'
ELEVENTH_REVIEW=WORK/'qa'/'review-11.json'
TERMS=BASE/'zh-terms.tsv'
VOLUMES=['0-1',*map(str, range(2,15)),'22']
RULES=[
    ('说话时，一个目标紧接着一个目标','语流中，一个目标紧接着一个目标'),
    ('语链','语流'), ('协同发音','协同构音'), ('发音部位','构音部位'),
    ('发音方式','构音方式'), ('发音位置','构音位置'),
    ('发音器官的大小','发声器官的大小'), ('发音器官','构音器官'),
    ('声带开始振动','声襞开始振动'), ('又使声带振动','又使声襞振动'),
    ('首节沿用试译中的“声带”，后文也称“声襞”。','本章所采用的术语“声襞”，通常也称“声带”。'),
    # Only the variants explicitly called taxophonic in the English master.
    # D227 (C variants) and D309 (space-time variants) are distinct.
    ('随语音环境而变的条件变体','随语音环境而变的条件音素'),  # F615
    ('表中所列的浊音变体','表列的浊音条件音素'),  # D56
    ('表中也列了几个重要的辅音变体','表中也列出重要的辅音条件音素'),  # D67
    ('这样的音串，元音前和词尾的浊音变体','等音串，元音前和词尾的浊音条件音素'),  # D73
    ('塞音音位也不再有狭音的条件变体','塞音音位也不再以狭音为条件音素'),  # D239
    ('不重叠时有延续音变体','单式有延续音条件音素'),  # D250
    ('中近音的种种条件变体','中的几种近音条件音素'),  # D281
    ('辅音的浊音变体出现在两个元音之间','辅音的浊音条件音素出现在元音之间'),  # D288
]
# D73 moves one full-width comma within a run of equal-width Chinese cells.
CELL=re.compile(r'[\u3400-\u9fff，]')
for old,new in RULES:
    assert len(old)==len(new) and all(a==b or CELL.fullmatch(a) and CELL.fullmatch(b)
                                      for a,b in zip(old,new)),(old,new)


def revise(text):
    for old,new in RULES:
        text=text.replace(old,new)
    return text


def glossary(text):
    text=text.replace('speech chain\t语流\t3.2.6–3.2.7\t指连贯说话时的音序，要考察词与词如何衔接。',
        'speech chain\t语流\t3.2.6–3.2.7、11.2、12.10 前标题、13.2、13.31、14.2\t连贯说话时一个音接着一个音，词与词之间也未必有停顿。')
    text=text.replace('speech chain\t语链\t11.2\t实际话语中一个音接一个音，词与词之间也未必有停顿。',
        'articulator\t构音器官\t2.13、2.16、11.2\t参与构音的器官。以舌尖和齿龈为例，前者能活动，后者相对固定。')
    text=text.replace('coarticulation\t协同发音\t12.1\t几个音段的发音动作相互配合、影响。',
        'coarticulation\t协同构音\t1.13、6.2.3、7.3、7.19、8.7、9.8、11.2、12.1\t构音动作在时间上重叠，彼此配合或影响。可以是相邻音段的动作，也可以是同一音段中不同器官的动作。')
    text=text.replace('taxophone\t条件音素\t1.5、22.69\t',
        'taxophone\t条件音素\t1.5、6.1.2、22.20、22.25、22.28、22.43、22.49、22.62、22.65、22.69\t')
    text=text.replace('vocal folds\t声襞\t1.13、1.18\t',
        'vocal folds\t声襞\t1.13、1.18、4.1.7.1、8.1、14.7\t')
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
    """Keep original advances, marked content and all non-edited glyphs."""
    fonts=page['/Resources']['/Font']
    faces={}
    for tag,ref in fonts.items():
        obj=ref.get_object()
        if not str(obj.get('/BaseFont','')).endswith(POSTSCRIPT):
            continue
        if ref.idnum not in cache:
            cache[ref.idnum]=(2 if obj['/Subtype']=='/Type0' else 1,get_encoding(obj)[1])
        faces[tag]=cache[ref.idnum]
    expected=CELL.findall(old)
    updated=CELL.findall(new)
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
                if CELL.fullmatch(c):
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


def revise_outlines(parent):
    """Edit titles in place so destinations and the original tree stay intact."""
    entry=parent.get('/First')
    while entry:
        item=entry.get_object()
        title=item['/Title']
        revised=revise(title)
        if title!=revised:
            item[NameObject('/Title')]=TextStringObject(revised)
        revise_outlines(item)
        entry=item.get('/Next')


def outline_index(pdf,transform=str):
    def walk(nodes):
        return [walk(x) if isinstance(x,list) else
                (transform(x.title),pdf.get_destination_page_number(x)) for x in nodes]
    return walk(pdf.outline)


def proof(src,dest):
    pdf=PdfReader(src)
    compact=lambda p: ''.join(p.extract_text().split())
    texts=list(map(compact,pdf.pages))
    text=''.join(texts)
    new=revise(text)
    outlines=outline_index(pdf,revise)
    if new==text and outlines==outline_index(pdf):
        return
    writer=PdfWriter(clone_from=pdf)
    if '/Outlines' in writer.root_object:
        revise_outlines(writer.root_object['/Outlines'])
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
    if changed:
        face=add_font(writer,changes)
        for i in changed:
            writer.pages[i]['/Resources']['/Font'][extra]=face
    writer.write(dest)
    checked=PdfReader(dest)
    assert outline_index(checked)==outlines,src.name
    pages=checked.pages
    assert len(texts)==len(pages)
    for i,p in enumerate(pages):
        assert compact(p)==texts[i],(src.name,i)
        assert p.mediabox==pdf.pages[i].mediabox
        assert len(p.get('/Annots',[]))==len(pdf.pages[i].get('/Annots',[]))
    check_pdf(dest)


def digest(path):
    return sha256(path.read_bytes()).hexdigest()


def check_digest(path,expected):
    data=path.read_bytes()
    if sha256(data).hexdigest()==expected:
        return
    # Git's text=auto can switch an entire text file between LF and CRLF
    # on checkout. Never normalize binary files or accept mixed line endings.
    if path.suffix in ('.txt','.tsv','.html') and data.count(b'\r\n') in (0,data.count(b'\n')):
        other=(data.replace(b'\r\n',b'\n') if b'\r\n' in data else data.replace(b'\n',b'\r\n'))
        if sha256(other).hexdigest()==expected:
            return
    raise ValueError(f'Unexpected contents of {path}')


def stages(part):
    if part=='pdf':
        return sorted(p for p in WORK.glob('NPT-ZH*.pdf') if 'Book' not in p.name)
    paths=[TERMS]
    for pattern in ('zh-*.txt','zh-*-notes.tsv','zh-*-figures.tsv','NPT-ZH*-aligned.tsv',
                    'NPT-ZH*.docx','NPT-ZH*.html'):
        paths.extend(sorted(p for p in WORK.glob(pattern) if 'Book' not in p.name))
    return paths


def stage(part):
    if SECOND_REVIEW.exists():
        raise ValueError('The second review is already in place. Use --check.')
    REVIEW.mkdir(parents=True,exist_ok=True)
    BEFORE.mkdir(parents=True,exist_ok=True)
    terms=glossary(TERMS.read_text(encoding='utf8'))
    rows=list(csv.reader(terms.splitlines(),delimiter='\t'))[1:]
    assert len(rows)==len({r[0].casefold() for r in rows}) and all(len(r)==4 for r in rows)
    body='<tbody>'+''.join('<tr>'+''.join('<td>'+escape(v)+'</td>' for v in t)+'</tr>' for t in rows)+'</tbody>'
    manifest={}
    log=REVIEW/(part+'.json')
    sources=stages(part)
    # Re-running the original command after publication must not discard
    # the reviewed files or replace their manifest with an empty one.
    for src in sources:
        backup=BEFORE/src.name
        if backup.exists() and digest(src)!=digest(backup):
            raise ValueError(f'{src.name} differs from the review baseline. '
                             'Use --check to verify an already published review.')
    for src in sources:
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


def verify(part,published=False):
    changes=json.loads((REVIEW/(part+'.json')).read_text(encoding='utf8'))
    allowed={p.name:p for p in stages(part)}
    assert changes and changes.keys()<=allowed.keys()
    for name,(old,new) in changes.items():
        check_digest(REVIEW/name,new)
        check_digest(BEFORE/name,old)
        if not published:
            assert digest(allowed[name]) in (old,new),name
    if published:
        # Check the transition from the frozen first review before comparing
        # the working editions. Unchanged files still use their original hashes.
        rounds=[]
        for num,manifest,volumes in (
                ('02',SECOND_REVIEW,('','-0-1','-0-5','-0-6')),
                ('03',THIRD_REVIEW,('-2','-0-5','-0-6')),
                ('04',FOURTH_REVIEW,('-2','-0-5','-0-6')),
                ('05',FIFTH_REVIEW,('-2','-0-5','-0-6')),
                ('06',SIXTH_REVIEW,('-2','-0-5','-0-6')),
                ('07',SEVENTH_REVIEW,('-2','-0-5','-0-6')),
                ('08',EIGHTH_REVIEW,('-2','-0-5','-0-6')),
                ('09',NINTH_REVIEW,('-2','-0-5','-0-6')),
                ('10',TENTH_REVIEW,('-2','-0-5','-0-6')),
                ('11',ELEVENTH_REVIEW,('-3','-0-5','-0-6'))):
            if not manifest.exists():
                continue
            assert int(num)==len(rounds)+2,manifest
            review=json.loads(manifest.read_text(encoding='utf8'))
            later=review[part]
            assert later and later.keys()<=allowed.keys()
            rounds.append(later)
            if part=='text':
                indexes=[BASE/f'zh-review-{num}.tsv']
                indexes.extend(WORK/'qa'/f'NPT-ZH{n}-check.tsv' for n in volumes)
                if num=='06':
                    indexes.append(WORK/'qa'/'NPT-ZH-2-necklace.tsv')
                if num=='08':
                    indexes.extend(WORK/'qa'/f'NPT-ZH-2-{name}.tsv' for name in ('signs','markers'))
                if num=='09':
                    indexes.extend(WORK/'qa'/f'NPT-ZH-2-{name}.tsv' for name in ('intonation','notation'))
                if num=='10':
                    indexes.append(WORK/'qa'/'NPT-ZH-2-forms.tsv')
                if num=='11':
                    indexes.append(WORK/'qa'/'NPT-ZH-3-forms.tsv')
                    assert set(review['previous_indexes'])=={f'NPT-ZH{v}-check.tsv' for v in volumes}
                    for old,ref in review['previous_indexes'].items():
                        check_digest(WORK/'qa'/'before-review-11'/old,ref)
                assert review['indexes'].keys()=={p.name for p in indexes}
                for p in indexes:
                    # The full LibreOffice reflow in round 11 moved examples.
                    if int(num)<11 and ELEVENTH_REVIEW.exists() and p.name in {
                            'NPT-ZH-0-5-check.tsv','NPT-ZH-0-6-check.tsv'}:
                        p=WORK/'qa'/'before-review-11'/p.name
                    check_digest(p,review['indexes'][p.name])
        for name,path in allowed.items():
            if name in changes:
                expected=changes[name][1]
            elif name=='zh-0-1-notes.tsv' and rounds and name in rounds[0]:
                assert not (BEFORE/name).exists()
                expected=None
            else:
                expected=digest(BEFORE/name)
            for later in rounds:
                if name not in later:
                    continue
                previous,updated=later[name]
                assert previous==expected and previous!=updated,name
                expected=updated
            check_digest(path,expected)
        print(part,len(allowed),'verified,',', '.join(
            f'{len(entries)} in review {n:02d}' for n,entries in enumerate([changes,*rounds],1)))
    return changes


def publish(part):
    if SECOND_REVIEW.exists():
        raise ValueError('The second review is already in place. Use --check.')
    changes=verify(part)
    for name,(old,new) in changes.items():
        target=TERMS if name==TERMS.name else WORK/name
        current=digest(target)
        if current==new:
            continue
        assert current==old,name
        tmp=target.with_suffix(target.suffix+'.reviewing')
        shutil.copy2(REVIEW/name,tmp)
        assert digest(tmp)==new and digest(target)==old,name
        tmp.replace(target)
    verify(part,published=True)


if __name__=='__main__':
    if not __debug__:
        raise SystemExit('Run without -O. The revision checks require assertions.')
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument('part',choices=['text','pdf'])
    mode=parser.add_mutually_exclusive_group()
    mode.add_argument('--publish',action='store_true')
    mode.add_argument('--check',action='store_true',help='Verify the published files without changing them')
    args=parser.parse_args()
    if args.check:
        verify(args.part,published=True)
    elif args.publish:
        publish(args.part)
    else:
        stage(args.part)

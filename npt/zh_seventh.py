"""Protected runs for chapter 7. Use source positions, including visually similar variants."""
import re
from io import BytesIO

PLATES={9:10,67:68,73:74,79:80}
# Paragraphs are numbered including empty cells in the English document.
GRIDS={119:(27,3),202:(40,3)}
LABELS={119:'其他写法 → 国际音标　　按列从上到下读，方括号内为国际音标',
        202:'国际音标 → 其他写法　　按列从上到下读，右栏首行接中栏末行'}
NOTES=[3,11,16,20,42,45,62,85,98,103,113,118,201,331,341,344,348]
BLANK={199,220,221,241,242,249,262,263,283,292,297,301,311,318}
CELLS={n for start,(h,w) in GRIDS.items() for n in range(start,start+h*w)}-BLANK
ORDER=[n for n in range(1,354) if n not in BLANK and n not in PLATES.values()]

# Positions in the original 1290-pixel-high reference pages. Extract directly
# from PDF rather than reconstructing the very forms under discussion.
SPECIMENS={
    37:(7,101,946,795,1039,'§7.9　改革前后的字样',
        '原书第 87 页。看第二行的两种元音字形，再看第三行的元音与辅音。转写中同一字符的两种印法会合并，区别以原页为准。'),
    343:(28,119,482,811,601,'§7.40　同一符号的不同字样',
         '原书第 108 页。请比较第一行各对符号的横画、弯钩和圈形。第一、三、七对在可编辑文本中各自共用一个码位。下文再以圈的大小区分元音与辅音，可对读 §7.9。'),
}


def specimens():
    import pypdfium2 as pf
    from transcribe import PDFS
    with pf.PdfDocument(PDFS[1]) as doc:
        for i,(n,left,top,right,bottom,title,note) in SPECIMENS.items():
            page=doc[n-1]
            w,h=page.get_size()
            unit=h/1290
            box=(left*unit,h-bottom*unit,w-right*unit,top*unit)
            with BytesIO() as buf:
                page.render(scale=4,crop=box).to_pil().save(buf,format='PNG')
                data=buf.getvalue()
            page.close()
            yield f'M{i}',(data,440,440*(bottom-top)/(right-left)),{'图题':title,'译注':note}

# The text uses square brackets for some editorial remarks, too.
PROSE={'[the D. R. of]','[velar or uvular]','[as the official ones]',
       '[and still have for many non-dominated authors]','[intense or normal]',
       '[as before the ‹reform›]','[even hysterical]'}
BRACKETS=r'\[\[[^\]]*\]\]|\[[^\]]+\]|⟨[^⟩]*⟩'
IPA=r'/[^/]{1,90}/'
PUA=r'[\ue000-\uf8ff\U000f0000-\U0010fffd]'
SPECIAL={
    16:r'k.rios|anánkē|κύριος, ανάγκη',
    17:r'kaara.',
    18:r'.o’e',
    19:r'è.è|.ú|[^\s]/[^\s]',
    20:r'ζέστη|s.(?= \[)|.ιόνι. γιάγια|λά.ανο. γάλα|faħħaa.',
    21:r'ba.da, sal.',
    58:r'./é|./è|./ó|./ò',
    83:PUA,
    110:PUA,
    113:PUA,
    116:r'\*/[^/]+/',
    200:r'\*{1,2}|., .(?= !)|.., ..(?=, \[)|.., ..(?=›)|'+PUA,
    327:r'[^\s,]+/[^\s,!]+',
    328:r'(?<!\S)[^\s,]{1,2} ?/[^\s,;.]{1,3}(?=[,. ;])',
    329:PUA,
    330:r'i, e, ., a., a, o, u|y, ., ., ü, ö, ., .|ε, α, ω',
    333:r's, .(?= \(Italian)|., .(?= are among)|.p’<, .z’<, .tl’<, .k’<|'+PUA,
    342:PUA,
    344:r'\U000f0588ˈb...|\U000f0588..ɛ..',
    346:r'\*\[[^]]+\]',
}


def ranges(n,text):
    if n in CELLS:
        yield 0,len(text)
        return
    parts=[SPECIAL[n]] if n in SPECIAL else []
    parts.append(BRACKETS)
    if n not in (19,25,58,327,328):
        parts.append(IPA)
    if n==25:
        parts.append('/ɹ/')
    for m in re.finditer('|'.join(parts),text):
        if m[0] not in PROSE:
            yield m.span()


COUNTS={**dict.fromkeys(CELLS,1),
        7:1,11:12,13:6,14:4,16:10,17:14,18:8,19:17,20:34,21:5,22:3,23:3,
        24:8,25:5,26:7,27:3,28:8,29:3,30:4,31:7,32:1,33:2,37:13,38:2,
        39:1,42:19,43:2,44:4,54:15,58:8,59:11,60:1,61:14,63:10,64:3,71:13,
        72:5,75:2,76:3,77:9,78:8,83:11,84:11,85:5,86:7,87:4,88:1,89:2,
        91:3,95:17,96:24,97:32,98:15,100:18,103:49,104:3,106:7,110:11,113:33,116:5,
        118:1,200:9,327:5,328:10,329:2,330:6,333:11,339:8,340:27,341:11,342:24,343:13,
        344:6,346:15,352:7,353:5,
        }


# The four IPA characters discussed explicitly as different printed designs.
# Representative locations are on the SAME lines in §7.40 at the same scale.
# Each entry has (shape ID, MAIN p. 28 paint sequence, advance in 1/1000 em).
FORMS={
    'ɟ':((670,1062,336),(929,1065,315)),
    'ʝ':((492,1078,294),(935,1081,300)),
    'ɣ':((653,1108,433),(936,1111,480)),
    'ɤ':((382,1161,440),(962,1169,470)),
}


def variant_evidence(items,work,pages=(1,30),expected=None,compounds=None,sources=None):
    """Join each occurrence to its own original design, never guess from Unicode."""
    from collections import Counter,defaultdict
    from contextlib import closing
    import sqlite3
    by_page=defaultdict(list)
    compounds=compounds or {}
    with closing(sqlite3.connect((work/'pages.sqlite').resolve().as_uri()+'?mode=ro',uri=True)) as db:
        db.row_factory=sqlite3.Row
        if sources is None:
            sources={p:(1,p) for p in {*range(pages[0],pages[1]+1),28}}
            page_title='MAIN 文件页'
        else:
            page_title='合卷文件页'
        for page,(volume,original) in sources.items():
            by_page[page].extend(db.execute(
                'SELECT page,seq,sid,cp,x,y,em,subset FROM evidence '
                'WHERE doc=? AND page=? AND cp IN (?,?,?,?) ORDER BY seq',
                (volume,original,*map(ord,FORMS))))
    table=[['段落','段内次序','原文书签',page_title,'绘制序号','字符','转写码位','原页字形编号','原页字体']]
    found={}
    counts=Counter()
    for item in items:
        result=[]
        for line in item.src:
            page=int(line['pdf_page'])
            start,end=int(line['first_seq']),int(line['last_seq'])
            paints=[r for r in by_page[page] if start<=r['seq']<=end]
            symbols=(c for c in line['text'] if c in FORMS or c in compounds)
            for r,symbol in zip(paints,symbols,strict=True):
                c,token=compounds.get(symbol,(symbol,symbol))
                sid=r['sid']
                assert c==chr(r['cp']) and sid in {f[0] for f in FORMS[c]}
                result.append((token,sid,page,r['seq']))
                counts[sid]+=1
                table.append([item.key,len(result),line['bookmark'],page,r['seq'],c,
                              f'U+{ord(symbol):04X}',sid,r['subset']])
        found[item.key]=result
    if expected is None:
        expected={382:14,653:11,670:10,492:9,936:5,962:5,929:2,935:1}
    assert counts==expected,counts
    return found,table,{(p,r['seq']):r for p,paints in by_page.items() for r in paints}


def reference_forms(positions,forms=FORMS):
    """Render original PDF fragments for inspection without replacing editable text."""
    import pypdfium2 as pf
    from transcribe import PDFS
    with pf.PdfDocument(PDFS[1]) as doc:
        pg=doc[27]
        w,h=pg.get_size()
        for c,pair in forms.items():
            for sid,seq,width in pair:
                r=positions[28,seq]
                assert r['sid']==sid and chr(r['cp'])==c
                x,y,em=r['x'],r['y'],r['em']
                # Include the negative side-bearing without the adjacent bracket.
                margin=.032 if sid in (492,929,935) else .012
                box=(x-margin*em,y-.32*em,w-x-(width/1000+.01)*em,h-y-.69*em)
                with BytesIO() as buf:
                    pg.render(scale=16,crop=box).to_pil().save(buf,format='PNG')
                    yield sid,buf.getvalue()
        pg.close()


def context_strips(evidence,positions,count=57,sources=None):
    """Read a one-line strip centered on each matching source occurrence."""
    import pypdfium2 as pf
    from transcribe import PDFS
    advances={sid:width for pair in FORMS.values() for sid,_,width in pair}
    keys=sorted((page,seq) for spans in evidence.values() for _,_,page,seq in spans)
    assert len(set(keys))==len(keys)==count
    from contextlib import ExitStack
    with ExitStack() as stack:
        docs={}
        for page,seq in keys:
            volume,original=sources[page] if sources else (1,page)
            if volume not in docs:
                docs[volume]=stack.enter_context(pf.PdfDocument(PDFS[volume]))
            r=positions[page,seq]
            pg=docs[volume][original-1]
            w,h=pg.get_size()
            y,em=r['y'],r['em']
            center=r['x']+advances[r['sid']]*em/2000
            box=(center-4.3*em,y-.32*em,w-center-4.3*em,h-y-.72*em)
            assert min(box)>0
            with BytesIO() as buf:
                pg.render(scale=4,crop=box).to_pil().save(buf,format='PNG')
                yield f'{page}-{seq}',buf.getvalue()
            pg.close()

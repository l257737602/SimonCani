"""Main volume, chapter 8. Select by original DOCX offsets, including table cells."""
import re

# The blank paragraphs in the printed tables, and both ornamental tails,
# occupy numbered paragraphs of their own in the English master.
BLANK={560,702,705,708}
GRIDS={472:(27,2),554:(8,6),628:(27,3)}
CELLS={i for start,(h,w) in GRIDS.items() for i in range(start,start+h*w)}-BLANK
PLATES={i:[i+1] for i in (365,371,384,418,421,425,429,431,442,530,533,
                          623,713,715,720,725,729,734,739,744,746,751)}
PLATES[720].append(722)
PLATES[739].append(741)
PICTURES={v for group in PLATES.values() for v in group}
ORDER=[i for i in range(354,760) if i not in BLANK|PICTURES]
SECTIONS=[*(f'8.{i}' for i in range(1,36)),'8.38','8.37','8.38','8.39']
LANG={
    'Spanish':'西班牙语','Norwegian':'挪威语','German':'德语','Swedish':'瑞典语',
    'Italian':'意大利语','Canadian French':'加拿大法语','French':'法语',
    'British English':'英国英语','New Zealand English':'新西兰英语',
    'American English':'美国英语','English':'英语','Somali':'索马里语',
    'Mandarin Chinese':'汉语官话','Flemish Dutch':'佛兰德斯荷兰语',
    'Neth. Dutch':'荷兰本土荷兰语','some Dutch accents':'荷兰语某些口音',
    'Arabic':'阿拉伯语','Russian':'俄语','Persian':'波斯语',
}
PUA=r'[\ue000-\uf8ff\U000f0000-\U0010fffd]'
SPECIAL={
    388:r'\d[A-F]\b',
    389:r'\b[01IoO]\b|'+PUA,
    390:r'0 1 2 3 4 5 6 7 8 9|'+PUA+'(?: '+PUA+')+',
    436:PUA,449:'fl'+PUA+'te',450:PUA+'uf|'+PUA,460:'kar'+PUA,
    467:PUA,608:PUA,709:r'\([=≡≠]\)',710:PUA+'{3}',
}


LABELS={
    472:'52 个元音音素及例词　　分栏自上而下读，左栏不圆唇，右栏圆唇。',
    554:'图 8.11 的测量表　　由高到低排列，单位为毫米。',
    628:'78 项符号对照　　先读左栏，再读中栏和右栏。每栏自上而下读。',
}
NOTES=(355,375,386,389,400,424,471,536,605,621,627,737)
COUNTS={
    367:2,373:1,374:3,376:4,377:3,378:4,381:2,382:1,383:3,386:2,388:10,
    389:7,390:2,392:1,393:6,394:4,400:7,403:3,405:6,406:15,414:6,417:7,
    420:4,424:2,427:3,428:10,434:7,435:5,436:9,440:2,441:5,444:8,447:6,
    448:6,449:7,450:9,451:2,452:1,454:8,455:10,456:10,457:11,459:11,460:9,
    461:4,462:23,463:10,464:5,465:6,466:13,467:8,468:15,469:7,470:3,526:10,
    527:12,528:1,544:35,545:3,546:4,547:4,548:14,549:6,550:28,602:1,603:6,
    608:3,609:3,610:8,611:4,615:12,617:6,618:7,619:16,620:3,621:6,622:39,
    709:3,710:7,711:7,712:1,732:11,733:2,737:5,738:5,739:2,758:1,
    **{n:1 for n in CELLS if 474<=n<=525 or n>=628 or (566<=n<=601 and (n-554)%6)},
}


def ranges(n,text):
    if n in CELLS:
        if 474<=n<=525:
            language=next(k for k in LANG if text.endswith(' '+k))
            yield 0,len(text)-len(language)-1
        elif n>=628 or (n>=566 and (n-554)%6):
            yield 0,len(text)
        return
    if n==375:
        return
    parts=[r'\[\[[^\]]+\]\]|\[[^\]]+\]|⟨[^⟩]+⟩']
    if n in SPECIAL:
        parts.append(SPECIAL[n])
    if n not in (359,370,400,710):
        parts.append(r'/[^/]{1,125}/')
    for m in re.finditer('|'.join(parts),text):
        if '8.9, as well' not in m[0]:
            yield m.span()


# Three multi-mark symbols have a single code in the transcription. Match the
# original three painted pieces, including the base, before making them links.
COMBINED={
    0xF7835:(2101,(962,1572,840)),
    0xF7545:(1349,(962,875,844)),
    0xF7573:(1395,(962,874,844)),
}


def variant_evidence(items,work,reverse):
    """Follow every printed U+0264 in the editable text, not the embedded plates."""
    from collections import Counter
    from contextlib import closing
    import sqlite3

    with closing(sqlite3.connect((work/'pages.sqlite').resolve().as_uri()+'?mode=ro',uri=True)) as db:
        db.row_factory=sqlite3.Row
        positions={(r['page'],r['seq']):r for r in db.execute(
            'SELECT page,seq,sid,cp,x,y,em,subset FROM evidence WHERE doc=1 AND '
            '((page BETWEEN 31 AND 67 AND cp=612) OR (page=28 AND seq IN (1161,1169)))')}
        for seq,parts in COMBINED.values():
            actual=db.execute('SELECT sid FROM evidence WHERE doc=1 AND page=60 '
                              'AND seq BETWEEN ? AND ? ORDER BY seq',(seq,seq+2))
            assert tuple(row[0] for row in actual)==parts
    table=[['段落','段内次序','原文书签','MAIN 文件页','基字绘制序号','基字','转写码位','原页字形编号','原页字体']]
    found={}
    counts=Counter()
    tokens={v:k for k,v in reverse.items() if len(v)==1 and ord(v) in COMBINED}
    pattern=r'ɤ[\u0300-\u036f]*|['+''.join(map(chr,COMBINED))+']'
    for x in items:
        raw=''.join(t.text for t in x.en)
        result=[]
        for line in x.src:
            page=int(line['pdf_page'])
            start,end=int(line['first_seq']),int(line['last_seq'])
            paints=sorted((seq,r) for (p,seq),r in positions.items() if p==page and start<=seq<=end)
            for (seq,r),m in zip(paints,re.findall(pattern,line['text']),strict=True):
                token=m
                if ord(m[0]) in COMBINED:
                    assert page==60 and seq==COMBINED[ord(m)][0]
                    token=chr(tokens[m])
                sid=r['sid']
                counts[sid]+=1
                result.append((token,sid,page,seq))
                table.append([x.key,len(result),line['bookmark'],page,seq,'ɤ',
                              ' '.join(f'U+{ord(c):04X}' for c in m),sid,r['subset']])
        if result:
            for token,_,_,_ in result:
                assert token in raw
        found[x.key]=result
    assert counts=={382:17,962:9}
    return found,table,positions

"""MAIN chapter 10. Persist printed list numbers separately from the diagram numbers."""
import re

from main_ten import section_numbers

CAPTIONS=(939,993,1020,1042,1113,1141,1149,1160,1192,1229,1248,1255,1265,1276,
          1285,1293,1302,1310,1356,1365,1398,1436,1453,1490,1512,1548,1555,1566,
          1568,1581,1583,1600,1617,1631,1640,1650,1656,1662,1680,1711,1725,1731,
          1749,1752,1758,1761,1765,1770,1774,1777,1779,1781,1784,1787,1790,1793,
          1796,1800,1802,1805,1811,1816,1819,1839)
ORNAMENTS=(950,1070,1143,1162,1312,1455,1602,1664,1754,1798,1843)
ORNAMENT_MARKS={'MAIN_'+str(page)+'_'+str(seq) for page,seq in (
    (95,2343),(100,1454),(103,901),(104,1092),(111,524),(117,1392),
    (124,1202),(127,465),(131,679),(137,268),(145,2270))}
PLATES={i:[i+1] for i in CAPTIONS}
PLATES[939]+=[941,942]
PLATES[1577]=[1578]  # Five unnumbered rows share a single larynx diagram.
for _i in ORNAMENTS:
    PLATES.setdefault(_i-2 if _i-2 in CAPTIONS else _i-1,[]).append(_i)
PICTURES={p for group in PLATES.values() for p in group}
ORDER=[i for i in range(929,1844) if i not in PICTURES]
assert len(PICTURES)==78 and len(ORDER)==837
NOTES=(929,938,949,995,1066,1088,1164,1165,1295,1358,1378,1415,1458,1492,1507,
       1572,1579,1619,1642,1665,1764,1769,1786,1799,1808,1815,1822,1824,1837,1842)

BRACKETS=r'\[+[^\[\]]+\]+'
PROSE=('[hard]','[medio]','[post]','[alveol.]','[alveolar]')
PRIVATE=r'[\ue000-\uf8ff\U000f0000-\U0010fffd]'
SPECIAL={
    1365:r'['+PRIVATE[1:-1]+'¹²³-]{2,}',
    1436:'¹'+PRIVATE+'¹',
    1769:PRIVATE+'aa'+PRIVATE+'|'+PRIVATE+'ii|mu'+PRIVATE+'{2}u',
    1772:PRIVATE+'{3}’',
    1773:'j'+PRIVATE,
    1799:PRIVATE,
    1815:'q'+PRIVATE+'{2}ān'+PRIVATE,
    1836:r'\d\d-\d\d-\d\d-\d\d',
}


def ranges(i,text):
    """Use the tab as a firm boundary, including the eight mismatched bracket pairs."""
    if '\t' in text:
        start=text.index('\t')
        if i==1152:
            j=text.index(' or ')
            yield 0,j
            yield j+4,start
        else:
            yield 0,start
        for m in re.compile(BRACKETS+r'|\([≠=≡][, ≠=≡]*\)|'+PRIVATE+'+').finditer(text,start):
            if m[0] not in PROSE:
                yield m.span()
    else:
        pattern=BRACKETS+r'|/[^/]+/'
        if i in SPECIAL:
            pattern+='|'+SPECIAL[i]
        for m in re.finditer(pattern,text):
            yield m.span()


TOPICS=dict(zip(section_numbers(),(
    '清单的编排|辅音音素总表|清单与配图的标记|'
    '鼻音|前部鼻音|后部鼻音|半鼻音|'
    '塞音|前部塞音|后部塞音|喉塞音|半塞音|'
    '塞狭音分组|塞狭音|有沟塞狭音|边塞狭音|带轻击或颤动的塞狭音|塞半狭音|有沟塞半狭音|'
    '闭塞时间缩短的半塞狭音|闭塞时间缩短的有沟半塞狭音|闭塞较松的半塞狭音|闭塞较松的有沟半塞狭音|'
    '狭音分组|狭音|喉狭音|有沟狭音|半狭音|有沟半狭音|'
    '近音|前部近音|舌背近音|后部近音|鼻化近音|减弱的喉近音|中间发声的喉近音|'
    '边化的舌尖舌叶近音|边化的舌背近音和半近音|'
    '颤音、轻击音与闪音|颤音|轻击音|闪音|狭颤音|狭轻击音|边化轻击音和边化闪音|'
    '边音分组|边音|单侧边音|狭边音|带轻击的边音|半边音|边化轻击音与带轻击的边音|'
    '无沟、半有沟和有沟|德语鼻音的协同构音|舌尖塞音|几组塞狭音|八种有沟狭音|'
    '中部近音与成狭程度|易混的齿龈音|从正面观察舌侧|舌面接触图|辅音腭位图|元音腭位图|'
    '辅音音素与变体|喉音与送气|送气的转写|英语元音前的 h|英语响音的清化|汉语官话的送气|'
    '同化与松紧程度|前面元音的影响|不成音节的元音音素|四种唇形|狭边音与发音偏差'
).split('|'),strict=True))


def variant_evidence(items,work,reverse,rows):
    """Keep the editable compound while locating the print design of its base."""
    import zh_seventh as seven
    bases={str(sid):c for c,pair in seven.FORMS.items() for sid,*_ in pair}
    aliases={v:chr(k) for k,v in reverse.items() if len(v)==1}
    compounds={}
    for row in rows(work/'main-forms.tsv'):
        if 91<=int(row['pdf_page'])<=145:
            for part in row['components_sid@x,y'].split():
                sid=part.split('@')[0]
                if sid in bases:
                    symbol=chr(int(row['code'][2:],16))
                    compounds[symbol]=(bases[sid],aliases[symbol])
    assert len(compounds)==14
    return seven.variant_evidence(items,work,(91,145),
                                  {670:18,492:10,653:10,936:11,382:1},compounds)


def references(items,work,rows):
    """Join by source positions, even where printed numbering restarts or repeats."""
    from contextlib import closing
    import sqlite3
    from main_ten import PLATES as crops

    links=[r for name in ('nasals','stops','details') for r in rows(work.parent/(name+'.tsv'))]
    entries=[x for x in items if x.role=='item' or x.key=='M1751']
    plates={x.figure['图题'].removeprefix('图 '):x.images[0][0] for x in items if x.figure}
    plates['10.6.5.2 旁图']=next(x.images[0][0] for x in items if x.key=='M1577')
    result={}
    with closing(sqlite3.connect((work/'pages.sqlite').resolve().as_uri()+'?mode=ro',uri=True)) as db:
        for x,r in zip(entries,links,strict=True):
            assert all(any(row['pdf_page']==r['list_page'] and
                           int(row['first_seq'])<=int(seq)<=int(row['last_seq']) for row in x.src)
                       for seq in r['list_seq'].split()),x.key
            fig=r.get('figure',r['section'])
            mark=plates[fig]
            _,pg,first=mark.split('_')
            assert pg==r['figure_page'],(x.key,fig,mark)
            _,(l,b,right,t),_=crops[int(pg),int(first) if first.isdecimal() else first]
            points=[]
            for seq,sid in zip(r['figure_seq'].split(),r['figure_sid'].split(),strict=True):
                gx,gy,em,shape=db.execute('SELECT x,y,em,sid FROM evidence '
                                          'WHERE doc=1 AND page=? AND seq=?',(int(pg),int(seq))).fetchone()
                assert shape==int(sid) and l<=gx<right and b<gy<=t,(x.key,seq,shape,sid,gx,gy)
                points.append((gx-.23*em,gy-.38*em,gx+.93*em,gy+.92*em))
            # Keep two boxes if a single list entry points to separate drawings.
            boxes=[]
            if not points:
                assert first=='larynx'
            elif fig in ('10.5.2','10.6.5.1'):
                assert len(points)==2
                boxes=points
            else:
                left,low,high_x,high_y=zip(*points)
                boxes=[(min(left),min(low),max(high_x),max(high_y))]
            bounds=[]
            for x0,y0,x1,y1 in boxes:
                x0,y0=max(l,x0),max(b,y0)
                x1,y1=min(right,x1),min(t,y1)
                bounds.append(','.join(f'{v*100:.3f}' for v in (
                    (x0-l)/(right-l),(t-y1)/(t-b),(x1-x0)/(right-l),(y1-y0)/(t-b))))
            result[x.key]=dict(mark=mark,figure=fig,box=' '.join(bounds),section=r['section'],
                               number=r['figure_no'] and r['figure_no'].zfill(2),
                               entry=r['list_no'] and r['list_no'].zfill(2))
    assert len(result)==651 and sum(bool(r['box']) for r in result.values())==646
    assert sum(bool(v['entry']) and v['number'].lstrip('0')!=v['entry'].lstrip('0')
               for v in result.values())==122
    return result

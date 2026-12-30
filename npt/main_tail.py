"""Source positions in MAIN 146–227. The 2015 title leaf resets the printed folios."""
from collections import Counter, defaultdict

CHAPTERS = [(146,'第 11 章'), (155,'非肺气流辅音'), (166,'11.22 类别符号'),
            (168,'Natural Tonetics 扉页'), (169,'第 12 章'), (178,'音高与声调'),
            (185,'重音'), (194,'第 13 章'), (197,'语调'), (218,'第 14 章')]
TITLES = {(146,0), (168,0), (169,0), (194,0), (218,0)}
SUBTITLES = {(169,18), (194,18), (218,18)}
SUBHEADS = {
    (146,23), (146,1925), (147,1347), (149,2451), (150,609), (152,1185),
    (153,150), (155,405), (155,844), (156,919), (157,599), (160,813),
    (162,30), (162,796), (163,1491), (164,2015), (165,1706),
    (169,55), (170,1209), (173,791), (174,3012), (176,1643), (178,1361),
    (181,29), (185,29), (188,1541), (190,3051),
    (194,37), (194,583), (195,1074), (195,2566), (196,580), (196,1834),
    (197,968), (200,733), (200,2307), (201,29), (203,1836), (206,1685),
    (210,262), (210,1639), (214,473), (215,2305),
    (218,775), (219,2061), (221,55), (222,276), (224,803),
}
CAPTIONS = {
    (148,781), (151,1205), (152,2330), (152,2255), (154,1501), (155,1661),
    (156,2598), (158,2769), (161,2771), (163,2741), (164,2492), (166,53),
    (171,1773), (178,1308), (180,995), (184,529), (184,1604), (188,2003), (188,2045),
    (196,521), (197,2258), (198,2571), (201,2314), (202,1472), (209,2274), (209,2129),
    (210,1594), (213,2319), (216,2619), (217,75), (220,1298), (220,1340), (221,0),
    (221,751), (222,2588), (223,2442), (224,281), (224,1188), (224,1316),
    (225,1614), (226,1639),
}
WRAPPED = {
    (154,1593), (154,1693), (155,1667), (155,1676), (161,2777), (161,2784),
    (161,2793), (163,2748), (163,2789), (164,2499), (164,2533), (166,60),
    (166,88), (213,2408), (224,377),
}
# Keep the original headings, including the discrepancy with running text.
REFERENCES = {(171,1773):'12.1', (198,2571):'13.2.2', (224,281):'14.7'}
# The caption of 11.5 is painted between the waves and some labels.
MORE = {(154,408):(1788,2129)}
ORDER = {'11.4':75, '11.6':200, '11.8':430, '11.9':245, '11.10':407,
         '11.11':280, '11.12':705}
PLATES = {
    (148,2349): (2466,(89,388,522,574),'11.1'),
    (151,2884): (2903,(136,430,427,480),'11.2'),
    (152,2283): (2329,(147,440,443,494),'11.3'),
    (152,2241): (2254,(80,63,526,156),'11.4'),
    (154,408): (1500,(77,171,534,713),'11.5'),
    (155,404): (404,(263,620,321,653),'§11.9'),
    (155,1630): (1660,(148,67,453,245),'11.6'),
    (156,2582): (2597,(88,68,520,156),'11.7'),
    (158,2742): (2768,(83,416,526,510),'11.8'),
    (161,2764): (2770,(154,212,480,307),'11.9'),
    (163,2733): (2740,(341,369,454,456),'11.10'),
    (164,2490): (2491,(330,225,448,329),'11.11'),
    (166,30): (52,(297,688,469,758),'11.12'),
    (167,0): (0,(263,170,321,203),'§11.22'),
    (168,157): (157,(263,498,321,531),'Tonetics157'),
    (168,269): (269,(263,192,321,225),'Tonetics269'),
    (178,2752): (2809,(123,418,461,480),'12.2'),
    (180,2101): (2199,(70,359,480,515),'12.3'),
    (184,'fig12_4'): (None,(68,469,519,616),'12.4'),
    (184,'fig12_5'): (None,(65,66,522,214),'12.5'),
    (188,1922): (2002,(94,491,491,568),'12.6'),
    (188,1882): (1921,(86,197,489,287),'12.7'),
    (193,29): (29,(275,443,333,476),'§12.27'),
    (196,2207): (2212,(179,550,409,618),'13.1'),
    (197,2102): (2257,(134,68,479,216),'13.2.1'),
    (198,2198): (2570,(91,274,468,418),'13.2.2.2'),
    (201,2245): (2313,(93,590,481,741),'13.3'),
    (202,2492): (2590,(153,280,412,433),'13.4'),
    (209,2157): (2273,(123,198,446,312),'13.5'),
    (209,2301): (2385,(123,71,464,161),'13.6'),
    (210,2503): (2577,(108,290,470,350),'13.7'),
    (213,2315): (2318,(156,580,439,728),'13.8'),
    (216,2565): (2618,(65,248,506,322),'13.9'),
    (217,30): (74,(78,592,454,737),'13.10'),
    (217,0): (0,(275,436,333,469),'§13.34'),
    (220,1403): (1491,(80,348,505,451),'14.1'),
    (220,1492): (1834,(69,112,512,301),'14.2'),
    (221,440): (548,(94,636,518,735),'14.3'),
    (221,549): (750,(91,69,523,464),'14.4'),
    (222,2582): (2587,(186,71,358,119),'14.6'),
    (223,2302): (2441,(84,540,525,735),'14.5'),
    (224,1182): (1187,(164,586,410,645),'4.7'),
    (224,1240): (1291,(106,403,473,454),'14.8'),
    (224,1292): (1315,(206,64,364,219),'14.9.A'),
    (225,889): (1613,(147,61,449,544),'14.9.B'),
    (226,947): (1638,(129,302,466,734),'14.9.C'),
    (227,1502): (1502,(275,368,333,401),'§14.8'),
}

# Ten blank paints mark gaps between the four groups of fig 12.1.
BLANK = {(171,i) for i in (1954,1955,2216,2217,2497,2498,2575,2576,2653,2654)}
BREAKS = {
    (154,1501), (155,405), (156,919), (158,2769), (163,2741), (165,1706),
    (166,53), (180,995),
    (210,1594), (215,2305), (216,1178), (224,803), (225,1614), (226,1639),
}
L_IN_PROSE = {(167,1067)}
SUBSCRIPT = 10000


def cells(page, lines):
    if page not in (166,167,171):
        return
    columns = defaultdict(list)
    for l in lines:
        seq = l.key[1]
        if l.y>765 or seq<{166:112,167:27,171:1822}[page] or l.key in BLANK:
            continue
        col = int(seq>={166:850,167:842,171:2395}[page])
        columns[col].append(l)
    expected = {166:(43,43),167:(37,37),171:(20,16)}
    assert tuple(map(len,(columns[0],columns[1])))==expected[page]
    for j,lines in columns.items():
        for i,l in enumerate(lines):
            # The four group headings occupy only the first column.
            row = i+i//4+1 if page==171 and j==1 else i
            l.cell = row,j
            if page==171 and j==1:
                assert abs(l.y-columns[0][row].y)<1.5


def category_tab(line):
    if not line.cell or line.page not in (166,167):
        return None
    x = {166:(103.3,328.5),167:(91.1,316.2)}[line.page][line.cell[1]]
    i = next(i for i,r in enumerate(line.items) if r['x']>=x-.55)
    return i or None


def section_numbers():
    for chapter,end,part in ((11,22,17),(12,27,None),(13,34,23),(14,8,None)):
        for n in range(int(chapter!=14),end+1):
            if n==part:
                for i in range(1,4):
                    yield f'{chapter}.{n}.{i}'
            else:
                yield f'{chapter}.{n}'


def records(db):
    """Read the independent inventory in page order, including late overprints."""
    return db.execute(
        'SELECT page,paint_seq,shape_ids,kind,label,reference,note FROM readings '
        'WHERE doc=1 AND page BETWEEN 146 AND 227 ORDER BY page,CAST(paint_seq AS INT),id')


def check_readings(db,lines):
    positions = {(l.page,r['seq']):(l,r['sid']) for l in lines.values()
                 if l.page>=146 for r in l.items}
    counts = Counter()
    labels = set()
    n = 0
    for page,seq,shapes,kind,label,_,_ in records(db):
        found = [positions[page,int(s)] for s in seq.split()]
        line = found[0][0]
        assert all(l is line for l,sid in found)
        assert [sid for l,sid in found]==list(map(int,shapes.split()))
        n += len(found)
        counts[kind] += 1
        if kind=='类别符号':
            assert line.cell and line.text.count('\t')==1 and line.mark not in labels
            labels.add(line.mark)
        elif kind=='音节性':
            assert line.cell[1]==1 and line.cell[0]%5
        elif kind=='搭嘴音':
            index = counts[kind]-1
            assert page==159 and not line.figure and len(found)==2
            assert label.endswith(f'第 {index//4+1} 组第 {index%4+1} 项')
        elif kind in ('下标组','发声图组','主调','声线图'):
            assert line.figure
            if kind=='发声图组':
                assert line.key==(154,408) and label.endswith(f'· {len(found)} 格')
            if kind=='声线图':
                assert page in (225,226) and shapes=='3096'
    assert sum(counts.values())==966 and n==1704
    assert (counts['类别符号'],counts['音节性'],counts['搭嘴音'],counts['发声图组'],
            counts['主调'],counts['声线图'],counts['章号连字'])==(149,112,104,66,33,21,20)
    assert labels=={k for k,l in lines.items() if l.page in (166,167) and '\t' in l.text}
    assert chr(0xf0000+2777) in positions[146,1374][0].text
    assert lines['MAIN_167_185'].text.startswith(chr(0xf0000+350)+'\t')
    assert lines['MAIN_167_185'].reading.startswith('∅\t')
    assert 'fig 4.7.' in lines['MAIN_224_281'].text
    assert 'fig 14.7' in lines['MAIN_224_281'].reading

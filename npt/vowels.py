"""Chapter 8 cross-checks by row, column and running text in the fixed MAIN PDF."""
import csv
from plan import HALF, OUT, u

POTENTIAL=set('A4 B4 C4 D4 C5 D5 E5 F5'.split())
HEIGHTS='高 次高 半高 半低 次低 低'.split()
PLACES='前 前央 央 后央 后'.split()
# Positions in the six rows of Fig. 8.9 and at the right of the table for §8.30.
SHORT_HALF=['A0 A2 A3','B0 B1 B3','C0 C1 C3','D0 D2 D3','E0 E1 E3','F0 F2 F3']
# The author uses column first, e.g. 2F. Retain the project's F2 as a separate key.
def description(slot):
    row,col=slot
    return slot+' / '+slot[::-1]+' · '+HEIGHTS[ord(row)-65]+PLACES[int(col)%5]+('圆唇' if col>='5' else '不圆唇')
def verify_vowels(book):
    p=book.p;add=book.add
    cols=[r+str(c) for c in range(10) for r in 'ABCDEF']
    rows=sorted(cols)
    assert set(rows)==set(p.slots)
    short=' '.join(SHORT_HALF).split()
    def key(s):return p.vowels[s][1]
    def put(page,ref,q,slot,half=False,note=''):
        base=p.slots[slot];letter=chr(p.vowels[base][0])
        flag='潜在' if slot in POTENTIAL else '实列'
        if half:
            label=slot+' / '+slot[::-1]+' · 半圆唇'
            if slot=='A1':note+='原形为倒置 i，上置反弧。开启 ss01 按图 8.10 排印。'
            add(page,ref,q,HALF[slot],label,letter+'\u032e','半圆唇',note,'ss01=1')
        else:
            add(page,ref,q,base,description(slot),letter,'项目码',flag+'。'+note)
    for page,ref,items in [(32,'8.1',[(3052,'A0'),(3050,'F0'),(3053,'F4'),(3055,'A9')]),
                           (33,'8.2',[(2771,'A0'),(2772,'A9'),(2773,'F0'),(2775,'F4')]),
                           (35,'§8.6',list(zip([816,819,822,825,1459,1462,1465,1468],sorted(POTENTIAL,key=lambda s:s[::-1])))),
                           (36,'§8.6',[(1186,'F2'),(1195,'A0'),(1204,'A9'),(1213,'C6'),(1225,'C2')])]:
        for q,s in items:put(page,ref,q,s)
    # Bracketed example heads on p.131. Never infer a slot from the example language.
    languages=('西班牙 德 意大利 意大利 意大利 英语 索马里 英语 英语 普通话 阿拉伯 法 '
               '俄 德 英语 英语 英语 西班牙 普通话 英语 普通话 普通话 美式英语 美式英语 荷兰 荷兰 '
               '挪威 瑞典 法 德 法 法 法 加拿大法语 挪威 佛兰德荷兰 荷兰 新西兰英语 瑞典 荷兰 '
               '法 英语 法 法 法 波斯 西班牙 德 意大利 意大利 意大利 英式英语').split()
    heads=[q for x in (87,312) for q,s,*_ in book.area(51,x,x+2,63,485)]
    for q,slot,lang in zip(heads,[s for s in cols if s not in POTENTIAL],languages,strict=True):
        lang=lang if lang.endswith('语') or lang=='普通话' else lang+'语'
        put(51,'§8.21 例词',q,slot,note=lang+'例词。')
    # The lists on p.132 independently traverse the same grid in two orders.
    for start,end,ref,order in [(292,606,'§8.21 按列',[r+str(c) for j in range(5) for c in (j,j+5) for r in 'ABCDEF']),
                                (717,972,'§8.21 按行',rows)]:
        qs=[q for q,(s,*_) in book.pages[52].items() if start<=q<=end and s in p.vowels]
        for q,slot in zip(qs,order,strict=True):put(52,ref,q,slot)
    heads=[q for x in (94,243,392) for q,s,*_ in book.area(60,x,x+3,65,490)]
    for j,(q,slot) in enumerate(zip(heads,cols+short,strict=True)):
        put(60,'§8.30 对照',q,slot,j>=60,'只认定左侧 canIPA 项，右侧对照可能有多种读法。')
    # Independent grids of orograms, labiograms and palatograms.
    # The last panel interleaves 30 triples separated by printed commas.
    panels=[
        (45,'8.8',[692,637,581,525,469,416,349,293,238,182,125,70],'ur',50,540),
        (53,'8.10',[611,581,550,519,488,457,418,387,357,325,294,263,223,192,162,131,99,69],'uhr',50,540),
        (62,'8.15 上',[484,468,451,434,417,401],'both',174,438),
        (65,'8.20',[592,576,559,542,524,509],'both',100,350),
        (65,'8.21',[386,324,261,197,134,70],'triple',54,520),
        (52,'8.9',[289,248,204,160,117,72],'lips',55,540)]
    for pg,ref,axes,mode,left,right in panels:
        for i,y in enumerate(axes):
            row='ABCDEF'[i%6]
            a=[row+str(j) for j in range(5)];b=[row+str(j) for j in range(5,10)]
            if mode=='both':spec=a+b
            elif mode=='triple':spec=[s for x,z in zip(a,b) for s in (x,'~'+x,z)]
            elif mode=='lips':spec=a+['~'+s for s in SHORT_HALF[i].split()]+[b[0],b[2],b[3],b[1],b[2],b[3],b[4]]
            else:spec={'u':a,'h':['~'+s for s in a],'r':b}[mode[i//6]]
            observed=sorted((x,q) for q,s,x,cy,e in book.area(pg,left,right,y-4,y+4) if s not in (147,149,1479,1480,206))
            assert len(spec)==len(observed),(pg,ref,y,spec,observed)
            for n,((x,q),s) in enumerate(zip(observed,spec)):
                note=''
                if mode=='lips':
                    note=('展唇' if n==0 else '中性' if n<5 else '半圆唇' if n<8 else '垂直圆唇' if n<11 else '突出圆唇')+'栏。'
                put(pg,ref,q,s.lstrip('~'),s.startswith('~'),note)
    # Neutral British English. Preserve the three length marks as part of the group.
    for ref,qs in [('8.6',[1011,1018,1014,1016,1020,1032,1024,1012,1026,1030,1028,1022]),
                   ('8.7',[992,1009,1001,1007,999,990,997,1005,995,988,993,1003])]:
        for q,slot in zip(qs,'A0 A8 B1 B8 C2 D0 D2 D9 E2 F0 F3 F9'.split()):
            if slot in ('D2','D9','F3'):
                s=p.slots[slot]
                add(43,ref,[q,q+1],[s,282],description(slot)+' · 长',chr(p.vowels[s][0])+'ː','项目码')
            else:put(43,ref,q,slot)
    # Different tasks for superficially related marks: lip rounding vs position in a cell.
    add(43,'§8.11',39,271,'F2 · 格内中央','a','项目码')
    positions={1029:'上移',1028:'下移',1030:'前移',1031:'后移',1032:'上移并前移',1035:'下移并后移',1034:'上移并后移',1033:'下移并前移'}
    for q,(s,label) in zip(range(872,894,3),positions.items()):
        add(44,'§8.11',q,s,label,chr(p.rows[s]['cp']),'项目码')
    for q,s in zip(range(54,83,4),[1028,1034,1030,1032,1029,1033,1031,1035]):
        add(43,'§8.11',[q,q+1],[271,s],'F2 · '+positions[s],'a'+chr(p.rows[s]['cp']),'项目码')
    for q,s,t in [(106,396,'\u0323'),(149,1379,'\u0333'),(260,1475,'ẹ'),(263,545,'ạ'),(266,546,'ị'),(269,1476,'y\u0307')]:
        note='y 的点在上方，可输入 U+1E8F。前面三例的点都在下方。' if s==1476 else ''
        add(44,'§8.11',q,s,'格内中央',t,'定位标记',note)
    for q,s in [(994,1477),(997,1478)]:
        add(44,'§8.11',q,s,'上移' if q==994 else '下移','o'+chr(0x31d if q==994 else 0x31e),'形似候选')
    add(44,'§8.11',[1230,1231],[1031,1031],'重复 · 幅度大','꭫꭫','项目码')
    add(44,'§8.11',[1366,1367,1368],[1479,1031,1480],'括号 · 幅度小','(꭫)','项目码')
    for q,s,desc in zip([1482,1489,1491,1494,1497,1503,1506,1509,1512],range(1481,1490),
                           '中央 上 下 左 右 左上 右下 左下 右上'.split()):
        add(44,'§8.11',q,s,'格内示意 · '+desc,'','示意图')
    # Halfway symbols lie BETWEEN cells. In particular #1526 occurs on two axes.
    between=[[1532,1545,1550,1554,1536,1558,1562,1534],[1533,1544,1549,1555,1537,1559,1563,1535],
             [1526,1543,1548,1553,1556,1560,1564,1528],[1527,1542,1547,1552,1557,1561,1565,1529],
             [1538,1567,1546,1551,1502,1566,1541],[1539,1530,1531,1540]]
    assert len({s for line in between for s in line})==43
    def special(pg,ref,q,s,label,note=''):
        cp=p.rows[s]['cp']
        add(pg,ref,q,s,label,chr(cp) if cp in book.cm else '','原形码' if cp in book.cm else '仅校样',note)
    for pg,ref,axes in [(59,'8.12',[148,131,115,98,82,73]),(62,'8.15 中',[370,353,337,320,304,295])]:
        for i,(y,ids) in enumerate(zip(axes,between)):
            observed=sorted((x,q) for q,s,x,cy,e in book.area(pg,145,450,y-3,y+3))
            places=[0,1,2,3]+([6,7,8,9] if i<4 else [7,8,9] if i==4 else [])
            for (x,q),s,c in zip(observed,ids,places,strict=True):
                a='ABCDEF'[i]+str(c)
                b='ABCDEF'[i+1]+str(c) if i<5 else 'F'+str(c+1)
                special(pg,ref,q,s,a+' / '+b+' · 过渡','§8.29 写 42，图 8.12 与 8.15 中排各有 43 个位置。')
    for y,ids,labels in [(265,[1589,1588,1599],['A5/A6/B5/B6','A6/A7/B6/B7','A7/A8/B7/B8']),
        (247,[1590],['B6/B7/C6/C7']),(239,[1526,1598,1591],['C0/C1','C1/C2','C8/C9']),
        (230,[1597],['C2/C3/D2/D3']),(222,[1596,1595,1592],['D0/D1','D1/D2','D8/D9']),
        (213,[1594],['D2/D3/E2/E3']),(197,[1593],['E2/E3/F2/F3'])]:
        cells=sorted((x,q) for q,s,x,cy,e in book.area(62,150,450,y-3,y+3))
        for (x,q),s,label in zip(cells,ids,labels,strict=True):
            special(62,'8.15 下',q,s,label+' · 交界','按相邻格记录。#1526 也见于 C0/D0。' if s==1526 else '')
    for y,ids in [(595,[368,1605,311,1606]),(538,[390,1604,385,1602]),(480,[1435,1603,750,1601])]:
        cells=sorted((x,q) for q,s,x,cy,e in book.area(63,100,485,y-3,y+3))
        for j,((x,q),s) in enumerate(zip(cells,ids,strict=True)):
            if j%2:special(63,'8.16',q,s,key(ids[j-1])+' · 小舌咽化')
            else:put(63,'8.16',q,key(s))
    for y,ids in [(287,[1607,1613]),(232,[1608]),(177,[1609,1612,1615,1617]),(121,[1610,1611,1616]),(64,[1618])]:
        cells=sorted((x,q) for q,s,x,cy,e in book.area(63,100,480,y-3,y+3))
        for (x,q),s in zip(cells,ids,strict=True):special(63,'8.17',q,s,'普通话 · 侧化'+('及鼻化' if s in (1615,1616,1617) else ''))
    for q,s,label in [(1437,370,'A8 · 对照'),(1444,1619,'唇齿化'),(1445,1621,'i · 半软腭化')]:
        special(64,'8.19' if q==1445 else '8.18',q,s,label)
    for q,s in [(2310,344),(2313,1459),(2316,554),(2322,1577),(2319,344),(2335,1459),(2325,1579),(2338,554),(2328,1580),(2332,1578)]:
        special(61,'8.13' if q<=2316 else '8.14',q,s,'唇形对比','同形附标在不同尺度中需按所在格判读。')
    # One concise input sheet. Codes remain strings for round-tripping in spreadsheets.
    with (OUT/'vowels.tsv').open('w',encoding='utf-8-sig',newline='') as f:
        out=csv.writer(f,delimiter='\t',lineterminator='\n')
        out.writerow('slot book_id position status sid input_code example_seq half_sid half_input half_feature half_shape_code half_source'.split())
        for slot in rows:
            sid=p.slots[slot];cp=p.vowels[sid][0];hs=HALF.get(slot)
            item=next((r[5] for r in book.rows if r[4]=='§8.21 例词' and r[6]==str(sid)),'')
            assert bool(item)==(slot not in POTENTIAL)
            tail=[hs,u(cp)+' U+032E','ss01=1',u(p.rows[hs]['cp']),p.rows[hs]['source']] if hs else ['']*5
            out.writerow([slot,slot[::-1],description(slot).split(' · ')[1],'潜在' if slot in POTENTIAL else '实列',sid,u(cp),item,*tail])

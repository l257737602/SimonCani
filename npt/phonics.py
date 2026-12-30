"""Occurrence readings for MAIN 146–227. Use paint identity and placement.
References with § denote text. Bare numbers denote figures in the volume.
"""
import csv
from collections import Counter
from plan import OUT, TONE_SLOTS, u
from phonic_draw import WIDTHS, CELLS, BRACKETS


def record(book,pg,ref,q,s,label,note='',kind='原形码',trial=True):
    """q can be the first seq of a contiguous run, or the explicit order."""
    ids=[s] if isinstance(s,int) else list(s)
    qs=range(q,q+len(ids)) if isinstance(q,int) else q
    text=''.join(chr(book.p.rows[i]['cp']) for i in ids) if trial else ''
    book.add(pg,ref,qs,ids,label,text,kind,note)


def categories(book):
    # Each heading in Fig. 11.12 has its own letter or ligature.
    for y,ids,labels in [
        (747,[436],'辅音总类'),
        (729,[2185,2402,2485,2187,2189,2194,449],'塞音 塞擦音 擦音 近音 颤音 边音 鼻音'),
        (710,[2200,2199,2198,2186,2848,2847,2846],'缝隙塞擦音 沟槽塞擦音 缝隙擦音 沟槽擦音 外围近音 中央近音 边音或颤音'),
        (692,[2850,2849],'阻碍音 响音')]:
        row=sorted(book.area(166,290,500,y-2,y+2),key=lambda t:t[2])
        assert [t[1] for t in row]==ids
        for (q,s,*_),label in zip(row,labels.split(),strict=True):
            record(book,166,'11.12',q,s,label,'另见本页下方的分类表。')

    def column(x1,x2,ids,labels):
        cells=sorted(book.area(166,x1,x2,70,667),key=lambda r:-r[3])
        assert [s for _,s,*_ in cells]==ids
        for (q,s,x,y,e),label in zip(cells,labels.split(),strict=True):
            note=''
            if s in (460,436):
                if e<11:
                    note='原页缩至正常字号的 75%，另举短音写法。只用同一个底字无法保留字号差别。'
                else:
                    note='与下一行共用轮廓。这里是正常字号。'
            if s in (2871,2872,2873,2874):
                note='依照下方 T 形横竖画的方向区分，见相邻四行。'
            if s==2859:
                note='本表列作常态元音，正文还允许其他约定。'
            record(book,166,'§11.22',q,s,label,note,'类别符号',e>11)

    column(84,96,[
        460,460,2851,2827,2852,2853,2767,2854,1578,1577,2855,2856,2857,2858,2859,2860,
        436,436,2861,2862,2863,2864,2865,2866,2766,2770,2867,2868,2869,2870,2871,2872,
        2873,2874,2875,2194,2195,2876,2193,2196,2197],
        """元音 缩小的元音 缩短的元音 鼻化元音 清化元音 浊弱元音 清弱元音 半鼻化元音 圆唇元音 不圆唇元音
        前移元音 后移元音 降低元音 升高元音 常态元音 喉化元音
        辅音 缩小的辅音 缩短的辅音 伴喉塞的清辅音 成音节辅音 清化辅音 清弱辅音 浊弱辅音
        清辅音 浊辅音 圆唇辅音 不圆唇辅音 硬腭化辅音 软腭化或小舌化辅音
        前移辅音 后移辅音 较紧或较闭的辅音 较松或较开的辅音 喉化浊辅音
        边音 摩擦边音 清边音 边轻击音 单侧边音 半边音""")
    column(309,323,[
        2846,2877,2878,449,2879,2880,2849,2881,2882,2189,2883,2190,2192,2884,2191,2679,
        2847,2187,2592,2188,2595,2848,2850,2594,2486,2185,2328,2198,2487,2186,2488,2485,
        2885,2200,2403,2407,2199,2404,2408,2402,2886,2887,2405],
        """边音或颤音与轻击音 成音节的边音或颤音与轻击音 清边音或清颤音与轻击音
        鼻音 成音节鼻音 清鼻音 响音 成音节响音 清响音 颤音或轻击音 清颤音或清轻击音 摩擦颤音
        轻击音 边化轻击音 闪音 边化闪音 中央近音 近音 半近音 边化近音 边化半近音 外围近音
        阻碍音 喉近音 喉擦音 塞音 半塞音 缝隙擦音 缝隙半擦音 沟槽擦音 沟槽半擦音 擦音总类 半擦音总类
        缝隙塞擦音 缝隙塞半擦音 缝隙半塞擦音 沟槽塞擦音 沟槽塞半擦音 沟槽半塞擦音
        塞擦音总类 塞半擦音总类 半塞擦音总类 边塞擦音""")

    left="""颤音或轻击类塞擦音 词位 语法单位 节奏组 弱化节奏组 语音音节 弱化音节 轻音节 重音节 零音
        靠近元音 靠近辅音 有声释放 无声释放 清辅音加喉音 浊辅音加喉音 挤喉音 内爆音 吸气搭嘴音 鼻化搭嘴音 鼻冠辅音
        主重音 次重音 弱重音 失去原重音 超强重音 长音 半长音 略短于长音 略短于半长音
        话语末元音 停顿后元音 词末元音 词首元音 音节末元音"""
    right="""词内元音 停顿 潜在停顿 较长停顿 低位插语 中位插语 引语
        终结调 疑问调 悬接调 继续调 疑问前调 命令前调 强调前调 法语补充疑问前调
        强重音调 中重音调 弱重音调 超强重音调 降调 升调 日语音高骤降 移位号 副语音成分或字素
        语音转写 音位转写 精细语音转写 精细音位转写 可省略的成分 潜在成分"""
    for x1,x2,labels in [(68,85,left),(289,311,right)]:
        entries=book.area(167,x1,x2,236,750)
        lines={}
        for q,s,x,y,e in entries:
            line=next((b for b in lines if abs(y-b)<3),y)
            lines.setdefault(line,[]).append((q,s))
        for y,label in zip(sorted(lines,reverse=True),labels.split(),strict=True):
            qs,ids=zip(*lines[y])
            note='只对照示例中印出的符号，不按普通标点自动替换。' if x1>100 else ''
            if label=='较长停顿':
                note='此处为双竖线。§13.4 分列单、双、三竖线，分别表示短、中、长停顿。'
            elif label=='潜在停顿':
                note='本页用三点 #2900。§13.4 的 #3047 是三段短竖线。'
            elif label in ('弱重音','失去原重音'):
                note='这里是公式中的显式标法，参看 §12.22 的区别。'
            record(book,167,'§11.22',qs,ids,label,note,'类别符号')
    # Inset alternatives in parentheses, distinct from the leading symbol.
    for label,group in [
        ('强重音调',[(1208,985),(1210,268),(1212,1122),(1214,413)]),
        ('中重音调',[(1252,461),(1254,1009)]),('弱重音调',[(1289,405),(1291,396)]),
        ('超强重音调',[(1327,2908),(1329,400),(1331,2909),(1333,2910)]),
        ('降调',[(1375,409),(1376,2912),(1378,2913),(1379,2828),(1380,2914)]),
        ('升调',[(1407,408),(1408,2805),(1410,2916),(1411,410),(1412,2917)]),
        ('移位号',[(1507,1030),(1509,1028),(1511,1029),(1513,1033),(1515,1032),(1517,1034),(1519,1035)])]:
        for j,(q,s) in enumerate(group,1):
            record(book,167,'§11.22',q,s,f'{label} · 括号内第 {j} 形')


def chapter11(book):
    for pg,ref,q,s,label in [
        (146,'§11.1',1604,2779,'普通话例词 · 斜体 i 上双点及锐音符'),
        (149,'§11.3',42,2781,'普通话例词 · 斜体 ǒ'),
        (149,'§11.3',63,2782,'普通话例词 · 斜体 ǔ'),
        (150,'§11.5',520,2784,'has she · 上圈形'),
        (154,'11.5',784,2799,'法语 poids · 下圈形'),
        (154,'11.5',1038,2781,'普通话例词 · 第一处斜体 ǒ'),
        (154,'11.5',1047,2781,'普通话例词 · 第二处斜体 ǒ'),
        (165,'§11.21',1288,2845,'普通话例词 · 斜体 i 上双点及长音符'),
        (174,'§12.8',166,2799,'法语 poêle · 下圈形')]:
        note='此为拼写中的斜体。按原字形试排，不能把提取值当作音标。' if s in (2779,2781,2782,2845) else ''
        record(book,pg,ref,q,s,label,note)
    for q in (1171,1371):
        record(book,164,'§11.20',q,2838,'歌唱时不展唇 · 小型大写 I 下点',
               '此段用下点帮助记忆唇部状态。与 §8.11 中的格内位置分开。')

    # Figure labels, in visual order. Two subscripts are painted out of order.
    for q,s,label in [
        (2357,1707,'p(i)'),([2388,2433],[280,271],'p(a)'),(2378,1636,'p(u)'),
        ([2367,2432],[280,287],'p(l)'),(2454,1048,'h(i)'),(2464,1002,'h(u)'),
        (2429,667,'k(i) · 左'),(2409,1424,'k(i) · 右'),(2399,183,'k(a)'),
        (2419,1742,'k(u)'),(2444,552,'(n)o(n)')]:
        sub=isinstance(q,list)
        record(book,148,'11.1',q,s,'协同发音 · '+label,
               '后补的小号下标。单列两个原形码不能还原相对位置。' if sub else '',
               '下标组' if sub else '原形码',not sub)
    for q,s in [(2889,280),(2899,183)]:
        record(book,151,'11.2',q,[s,897,345],'连续塞音 · 首音无声释放')
    for q,s in [(2315,287),(2320,2132),(2325,2133),(2292,270),(2297,616)]:
        record(book,152,'11.3',q,[345,897,s],('边音' if q>=2315 else '鼻音')+'释放')
    for pg,ref,label,entries in [
        (152,'11.4','鼻冠音',[(2243,151),(2241,128),(2245,276),(2249,352),(2247,133),(2251,352)]),
        (155,'11.6','挤喉音',[(1630,280),(1642,278),(1645,183),(1633,1634),(1636,1089),(1639,133)]),
        (156,'11.7','内爆音',[(2582,151),(2584,128),(2586,276),(2588,277)]),
        (158,'11.8','搭嘴音',[(2744,280),(2742,1912),(2746,352),(2748,1089),(2750,476),(2753,691)])]:
        for j,(q,s) in enumerate(entries,1):
            pair={152:[975 if j<6 else 2789,s],155:[s,952],156:[1081,s],158:[1087,s]}[pg]
            record(book,pg,ref,q,pair,f'{label} · 图中第 {j} 项',
                   '末项使用鼻化搭嘴标记，另对照图 11.8。' if pg==152 and j==6 else '')
    for j,(q,s) in enumerate([(2768,275),(2769,271),(2770,127),(2764,548),(2765,1163),(2767,553)]):
        record(book,161,'11.9',q,s,('口元音' if j<3 else '鼻化元音')+f' · 第 {j%3+1} 列')

    # Each set in §11.15 has the same four prefixes. Several break across
    # lines, so use the explicit reading order, not horizontal whitespace.
    labels="""双唇 双唇 圆唇双唇 圆唇双唇 唇齿 齿音 齿音另写 沟槽齿音 圆唇沟槽齿音
        沟槽唇齿音 齿唇音 齿龈 齿龈 龈后 龈后 龈后 舌尖硬腭
        圆唇舌尖硬腭 圆唇舌尖硬腭 圆唇舌尖硬腭 圆唇舌尖硬腭 圆唇舌尖硬腭
        前硬腭 前硬腭 前硬腭 圆唇前硬腭"""
    starts=[273,291,330,348,380,447,466,499,544,593,632,670,688,720,737,755,788,831,849,867,885,903,987,1004,1022,1063]
    rows=book.pages[159]
    for j,(start,label) in enumerate(zip(starts,labels.split(),strict=True),1):
        assert rows[start][0]==309
        end=next(q for q in rows if q>start and rows[q][0]==314)
        fields=[q for q in rows if start<q<end and rows[q][0] in (1087,2789)]
        for i,(q,prefix) in enumerate(zip(fields,[1087,2789]*2,strict=True)):
            suffix=rows[q+1][0]
            record(book,159,'§11.15',q,[prefix,suffix],f'{label} · 第 {j} 组第 {i+1} 项',
                   '鼻化搭嘴前标。' if i%2 else '普通搭嘴前标。','搭嘴音')
    categories(book)


BOX_LABELS={
    725:'清音',2790:'浊音',718:'清弱音',2791:'浊弱音',2792:'先清后浊',
    2793:'中间清音',2794:'先浊后清',717:'喉塞',2803:'嘎裂声',2812:'假声',
    3062:'浊弱音',3063:'气声与耳语的中间型',3064:'普通浊声',
    3065:'混合发声 1',3066:'混合发声 2',3067:'混合发声 3',3068:'混合发声 4',
    3069:'嘎裂声',3070:'假声',3071:'紧声',3072:'粗糙声',
}


def phonation(book):
    assert BOX_LABELS.keys()==CELLS
    # Group the 340 cells by their coordinates. Some are painted after the
    # examples. The tall falsetto row shares a baseline band, not an exact y.
    bands=[694,642,588,539,484,428,373,317,261,205]
    runs=[]
    for j,(y,n) in enumerate(zip(bands,[6,6,6,5,8,6,6,7,6,10],strict=True),1):
        cells=sorted((x,q,s,e) for q,s,x,yy,e in book.area(154,60,540,y-3,y+3) if s in CELLS and e>20)
        groups=[]
        for x,q,s,e in cells:
            if not groups or x-groups[-1][-1][0]>9:
                groups.append([])
            else:
                assert abs(x-groups[-1][-1][0]-e*.311)<.15
            groups[-1].append((x,q,s))
        assert len(groups)==n,(j,len(groups))
        for k,g in enumerate(groups,1):
            qs=[q for x,q,s in g]
            ids=[s for x,q,s in g]
            record(book,154,'11.5',qs,ids,f'发声图第 {j} 行第 {k} 组 · {len(ids)} 格',
                   '按印刷位置从左到右。图格连续排印，不对应相邻文字的输入字符。','发声图组')
            runs.extend(ids)
    assert len(runs)==340 and len(set(runs))==10

    # The author defines the symbols in the text immediately below the chart.
    # Chapter 14 uses dot matrices in place of the earlier wave pattern.
    for pg,ref,entries in [
        (154,'§11.9',[(59,725),(90,2790),(183,718),(221,2791),(353,2792),(381,2793),(405,2794)]),
        (155,'§11.9',[(78,717),(299,2803),(370,2812)]),
        (220,'14.2',[(1567,717),(1612,725),(1613,3064),(1568,718),(1569,3062),(1611,3063),
                       (1831,3065),(1832,3066),(1833,3067),(1834,3068)]),
        (221,'14.3',[(545,3069),(546,3070),(547,3071),(548,3072)])]:
        for q,s in entries:
            note='发声示意图单元。与转写符号分开。'
            if s in (2803,2812):
                note+=f'本处提取值为{"Ú" if s==2803 else "∏"}。与图 14.3 的点阵形对照。'
            if s in (3069,3070):
                note+='§11.9 使用波线，外框与这里相近。'
            record(book,pg,ref,q,s,BOX_LABELS[s],note,'发声图例')


def micro(book):
    # Fig. 12.1. Split at printed commas and semicolons, not at glyph boundaries.
    labels="""开元音 中元音 闭元音 成音节辅音 中央或边化近音 颤音与轻击音及闪音 边音 鼻音
        外围近音 擦音 塞擦音 塞音 无声类元音 无声类响音 无声类连续音 无声类瞬时音"""
    lines=[332,318,304,290,260,246,232,218,187,173,159,145,115,101,87,73]
    for j,(y,label) in enumerate(zip(lines,labels.split(),strict=True)):
        spans=[[]]
        for q,s,x,b,e in sorted(book.area(171,340,520,y-2,y+2),key=lambda t:t[2]):
            if s in (206,249):
                spans.append([])
            elif s not in (309,314):
                spans[-1].append((q,s))
        assert len(spans)==[8,9,9,6,6,6,6,6,6,6,6,6,8,8,8,8][j],(j,label,spans)
        for k,span in enumerate(spans,1):
            qs,ids=zip(*span)
            note='小型大写 E 下置空三角。' if ids==(2929,) else ''
            record(book,171,'12.1',qs,ids,f'音节性等级第 {j//4+1} 组 · {label} {k}',note,'音节性')
    for pg,ref,entries in [
        (173,'§12.6',[(50,2936),(57,2936),(68,2937),(149,2937),(191,2937)]),
        (177,'§12.14',[(1199,2936),(1218,2936),(1235,2937),(1253,2937)]),
        (180,'§12.16',[(928,2937)])]:
        for q,s in entries:
            record(book,pg,ref,q,s,'日语例词 · '+('高位右尖号' if s==2936 else '低位右尖号'),
                   '原页在不同高度用近似形。保留位置，不把加号或等号写入转写。')

    # The small raised 'a' has the same outline but is 80% of full size.
    for pg,ref,labels,data in [
        (178,'12.2','缩短 普通 略短于半长 半长 略短于长 长',
          [(2809,2768,[271]),(2790,2761,[271]),(2800,2771,[271,2898]),
           (2786,2757,[271,341]),(2794,2777,[271,2897]),(2782,2753,[271,282])]),
        (188,'12.6','超弱 弱 半次重音 次重音 半主重音 主重音 半超强 超强',
          [(1948,1999,[271]),(1923,1974,[271]),(1939,1990,[3039,271]),(1926,1970,[461,271]),
           (1951,1984,[3042,271]),(1930,1966,[268,271]),(1957,1978,[3041,271]),(1934,1962,[400,271])])]:
        for i,((left,right,ids),label) in enumerate(zip(data,labels.split(),strict=True)):
            for side,q in [('左图',left),('右图',right)]:
                assert abs(book.pages[pg][q][3]-(9.68 if i==0 else 12.1))<.05
                record(book,pg,ref,q,ids,side+' · '+label,
                       '此处用缩小并抬高的 a。仅有底字码不能再现大小与位置。' if not i else '',
                       '时长' if pg==178 else '重音',i!=0)

    record(book,187,'§12.23',[2530,2538],[403,404],'希腊语拉丁转写的尖括号',
           '这对括号围住转写 dýnamis。这里只试排括号，两者之间的原文未列入输入。','括号对形')
    # Use ascending x, independent of the order of paint operations.
    contours=[
        '高平 半高平 中平 半低平 低平 高降 高半降 低半降 低降 低升 低半升 高半升 高升',
        '高降升 低降升 低升降 高升降 高平降 中平降 低平升 中平升 降至中平 降至低平 升至中平 升至高平',
        '全降 全升 全降后升 全升后降 高平后大降 大降后低平 大升后高平 低平后大升']
    slots={}
    for j,(y,names) in enumerate(zip([470,417,365],contours,strict=True),1):
        cells=sorted((x,q,s) for q,s,x,b,e in book.area(180,60,540,y-2,y+2) if s not in (309,314))
        for k,((x,q,s),name) in enumerate(zip(cells,names.split(),strict=True),1):
            pos=f'{j}.{k}'
            assert TONE_SLOTS[s]==pos
            record(book,180,'12.3',q,s,'主调 '+pos+' · '+name,
                   '按上方曲线描述相对走向。图中使用强重音形。','主调')
            slots[s]=pos
    assert slots==TONE_SLOTS

    # Adjacent examples pair a tone mark with the same light-syllable symbol.
    # Later lines compare the equivalent single and compound symbols.
    def follow(q,s,label):
        record(book,179,'§12.15' if q<2000 else '§12.16',q,[s,2893],label,
               '后一形为轻音节的示范符号。','调与重音')
    for label,qs,ids in [
        ('高平',[486,490,494,498,502],[2907,395,2802,625,2950]),
        ('中平',[507,511,515,519,523],[2951,2935,2952,2939,2953]),
        ('低平',[531,534,538,542,546],[2910,413,1009,396,2954]),
        ('半高平',[995,999,1003,1007],[2955,2956,2957,2958]),
        ('半低平',[1022,1026,1030,1034],[2959,2960,2961,2962]),
        ('中升高',[2107,2110,2114],[2915,408,2805]),
        ('低升中',[2120,2124,2128],[2916,410,2917]),
        ('高降中',[2185,2189,2193],[2911,409,2912]),
        ('中降低',[2198,2202,2206],[2913,2828,2914])]:
        for q,s,stress in zip(qs,ids,['超强','强','中','弱','减弱'][:len(qs)],strict=True):
            follow(q,s,label+' · '+stress+'重音')
    for q,s in [(575,2954),(631,2950)]:
        record(book,179,'§12.15',q,s,'无重音' if q==575 else '失去原重音',
               '此处是音系公式。§13.6 中同形用于段首或段末的音高。')
    for q,s in [(2480,2963),(2484,2964),(2489,2940)]:
        follow(q,s,'半升调' if q<2489 else '半降调')
    record(book,179,'§12.16',2493,[2893,2941],'半降调 · 后置',
           '此处的调号在音节示范符之后，保留原顺序。','调与重音')
    earlier=[(2723,[2828,405]),(2728,[410,396]),(2732,[413,405]),(2736,[395,405]),
             (2741,[408,405]),(2745,[409,625]),(2750,[409,396]),(2755,[409,396,405])]
    later=[(2924,2965),(2928,2966),(2932,749),(2935,2808),(2938,1130),(2941,2967),(2944,611),(2947,2968)]
    for j,((first,multi),(second,single)) in enumerate(zip(earlier,later,strict=True),1):
        for q,group,tag in [(first,multi,'旧式分写'),(second,[single],'单一调号')]:
            record(book,179,'§12.16',q,[*group,2893],f'复合调对照 {j} · {tag}',
                   '原文按相同顺序配对。保留两种输入，未添加全局替换。','复合调')
    compounds=[(q,s) for q,(s,x,y,e) in book.pages[179].items() if 3112<=q<=3173 and s in slots]
    assert len(compounds)==20 and {s for q,s in compounds}==set(list(TONE_SLOTS)[13:])
    for q,s in compounds:
        follow(q,s,'复合调列表 · 对应图 12.3 的 '+slots[s])
    for level,groups in [
        ('强',[(1301,1307),(1311,1317),(1321,1327)]),
        ('略弱于强',[(1485,1492),(1496,1502),(1506,1512)]),
        ('次重音',[(1567,1573),(1577,1583),(1587,1593)]),
        ('弱',[(1653,1661)]),
        ('超强',[(1690,1698),(1702,1708),(1712,1718)]),
        ('稍弱的超强',[(1755,1763),(1766,1772),(1776,1782)])]:
        for tag,(start,end) in zip(('平','降','升'),groups):
            entries=[(q,s) for q,(s,*_) in book.pages[180].items() if start<=q<=end]
            assert len(entries)==(5 if tag=='平' else 4)
            for j,(q,s) in enumerate(entries,1):
                note=''
                if level=='强' and tag=='降' and j in (1,4):
                    note='与上方图 12.3 同列的印形编号不同，分别保留。'
                if level=='略弱于强' and tag=='降' and j in (3,4):
                    note='第 3 与第 4 项实印同一字形 #2992，未推定替代字形。'
                record(book,180,'§12.16',q,s,f'{level} · {tag}调第 {j} 形',note,'调与重音')
    for i,(start,ids) in enumerate([(2067,[3032,395,2985]),(2077,[3033,818,3034]),
                                  (2087,[3035,749,3036]),(2096,[3037,611,748])],1):
        for j,level in enumerate(('超强','强','中')):
            record(book,180,'§12.16',start+j,ids[j],f'普通话 T{i} · {level}重音',
                   '按原书的分组和列序记录。','普通话声调')


def macro(book):
    for q,n,label in [(1642,1,'短停顿'),(1645,2,'中停顿'),(1649,3,'长停顿')]:
        record(book,195,'§13.4',q,[1114]*n,label,'对照 §11.22，保留竖线数量。','停顿')
    record(book,195,'§13.4',1726,3047,'潜在停顿','三段短竖线。与 §11.22 的三点 #2900 不同。','停顿')
    for q,s,label in [(1048,2954,'段尾降低'),(1132,2950,'段首升高')]:
        record(book,196,'§13.6',q,s,label,'此处描述段落边界。§12.15 用相同的空心圆表示重音状态。','段落')
    for name,s,a,b in [('疑问',630,2260,2264),('命令',2905,2308,2312),('强调',402,2290,2294)]:
        for q,tag in [(a,'音系'),(b,'语音')]:
            record(book,201,'13.3',q,s,name+'前调 · '+tag,'常态前调无标记。','前调')
    # In Fig. 13.4 the contour is a drawing. Record the printed marks only.
    forms={'终结':[90,396,396],'疑问':[181,405,625],'悬接':[249,396,405],'继续':[206,405]}
    for name,a,b in [('终结',2504,2508),('疑问',2555,2559),('悬接',2528,2532),('继续',2581,2585)]:
        marker,*tail=forms[name]
        record(book,202,'13.4',a,marker,name+'调 · 音系','此处的标点形表示语调。','语调')
        record(book,202,'13.4',range(b,b+2*(2+len(tail)),2),[405,268,*tail],name+'调 · 语音',
               '保留调核前后的点与重音。原图中的连续曲线单独处理。','语调')
    for name,a,b,extra in [('终结',2180,2185,2949),('疑问',2259,2264,2949),
                           ('悬接',2218,2223,2949),('终结',2371,2376,2954),('疑问',2330,2337,2950)]:
        marker,*tail=forms[name]
        ref,tag=('13.5','减弱') if extra==2949 else ('13.6','加强')
        prefix=[630] if extra==2950 else []
        for q,items,kind in [(a,[marker,extra],'音系'),(b,[405,268,*tail,extra],'语音')]:
            step=1 if kind=='音系' else 2
            seq=([q-2] if prefix else [])+[q+i*step for i in range(len(items))]
            record(book,209,ref,seq,[*prefix,*items],tag+name+'调 · '+kind,
                   '核对末尾空心圆的相对高度。','语调')
    for label,a,b,pair in [('低位插语',2520,2526,[809,810]),('中位插语',2547,2553,[2901,2902]),
                           ('引语',2568,2574,[2903,2904])]:
        for q,kind in [(a,'语音'),(b,'音系')]:
            record(book,210,'13.7',[q,q+2],pair,label+' · '+kind,'成对使用。','插语与引语')
    for label,first,s,q,detail in [
        ('常态',None,None,2603,[2949]),('疑问',2581,630,2590,[2950]),
        ('命令',2566,2905,2576,[2950,2954]),('强调',2607,402,2616,[3058])]:
        if first:
            for start,kind in [(first,'音系'),(first+4 if s!=2905 else first+5,'语音')]:
                record(book,216,'13.9',start,s,label+'前调 · '+kind,kind='前调')
        record(book,216,'13.9',q,detail,'声调语言 · '+label+'前调细写',kind='前调')
    for label,q,s,details in [
        ('终结',45,90,[(31,[625,396])]),
        ('疑问',48,181,[(71,[396,625,396]),(35,[396,625])]),
        ('悬接',54,249,[(42,[3059]),(57,[396,625]),(61,[625,396,625]),(66,[396,625,396])]),
        ('继续',51,206,[(39,[405])])]:
        record(book,217,'13.10',q,s,'声调语言 · '+label+'调',kind='语调')
        for j,(start,ids) in enumerate(details,1):
            record(book,217,'13.10',start,ids,f'声调语言 · {label}调第 {j} 形',
                   '按图从左到右。不同语调类别可以有相同的音高实现。','语调')


def para(book):
    def tag(pg,ref,q,s,label,note='',wide=False):
        ids=[s] if isinstance(s,int) else s
        left,right=(403,404) if wide else (397,401)
        record(book,pg,ref,q-1,[left,*ids,right],label,note,'副语音')
    record(book,219,'§14.2',1455,[403,404],'副语音尖括号',
           '此处对应 002 中的字宽变体 #403 与 #404，另见 §11.22。','副语音')
    record(book,220,'14.1',[1406,1409],[397,401],'正常音高范围','原图在括号内留白。','副语音',False)
    for q,s,label in [(1404,2950,'提高'),(1411,2954,'降低'),(1414,3058,'扩展'),
                      (1417,2949,'压缩'),(1462,3061,'提高并升降')]:
        tag(220,'14.1',q,s,'音高范围 · '+label)
    # Short labels and complete examples are separate things.
    for q,s,label in [(457,751,'嘎裂声'),(482,753,'假声'),(509,732,'紧声'),(536,733,'粗糙声')]:
        tag(221,'14.3',q,s,label,'对照同图的发声图例。')
    for q,s,label in [(581,460,'正常'),(663,3074,'受限'),(722,3078,'舌背前部'),
                      (749,3079,'缩小'),(701,3077,'舌背中部'),(677,3075,'舌背后部'),
                      (641,3073,'压缩'),(688,3076,'舌根')]:
        tag(221,'14.4',q,s,'舌位 · '+label,'中间字形连同左右括号分别绘制。',True)
    for q,s,label in [(495,398,'缓慢'),(544,3080,'急速'),(777,399,'节奏增强'),(948,3081,'节奏不规则'),
                      (1153,400,'力度增强'),(1282,461,'力度减弱'),(1526,1114,'无声犹豫停顿'),
                      (1555,618,'有声犹豫停顿'),(1853,3082,'唇化'),(1910,975,'鼻音色'),
                      (2019,1031,'后移'),(2158,1035,'咽化'),(2230,3083,'咽峡化'),
                      (2346,3084,'下颌僵硬'),(2394,3085,'双唇僵硬'),(2521,3086,'下颌前突'),(2549,3087,'下颌后缩')]:
        tag(222,'§14.5',q,s,label,'本例以尖括号限定作用范围。')
    for q,s in [(1677,368),(1680,311),(1683,385)]:
        record(book,222,'§14.5',q,s,'有声犹豫停顿 · 具体音值示例')
    for q,s,label in [(2359,3083,'咽峡化'),(2395,3093,'抬高喉头'),(2431,3094,'降低喉头')]:
        tag(223,'14.5',q,s,label)
    for q,s,label in [(2651,3086,'下颌前突'),(2679,3087,'下颌后缩')]:
        tag(222,'14.6',q,s,label,'图 14.6 在前一页，图 14.5 在后一页。')
    tag(223,'§14.5',117,3088,'去鼻化','波纹加斜杠，另见下方三个带横线的字母。')
    record(book,223,'§14.5',512,3088,'去鼻化 · 法语例句','原页只在整段转写外使用一对尖括号。')
    for q,s,label in [(259,3089,'带下伸钩形'),(265,3090,'m 形'),(270,3091,'n 形')]:
        record(book,223,'§14.5',q,s,'去鼻化 · '+label,'同一条横画贯穿字身。与鼻化附标分开。')
    tag(223,'§14.5',821,975,'鼻音色','对照去鼻化的 #3088。')
    for q,s,label in [(1593,756,'低语'),(1652,[757,757],'耳语'),(1728,754,'颤声'),
                      (1809,732,'紧声'),(1871,733,'粗糙声'),(1975,3092,'喉化声'),
                      (2060,753,'假声'),(2155,3093,'高喉位'),(2233,3094,'低喉位')]:
        tag(223,'§14.6',q,s,label)
    for q,ref in [(441,'§14.7'),(1237,'14.8')]:
        tag(224,ref,q,3095,'中声区扩展示意','四枚实心三角围成空心方格。仅记录作者图中的用法。')
    for pg,ref,count in [(225,'14.9.B',9),(226,'14.9.C',12)]:
        marks=[q for q,(s,*_) in book.pages[pg].items() if s==3096]
        assert len(marks)==count
        for q in marks:
            record(book,pg,ref,q,3096,'声线图 · 六瓣星号',
                   '§14.8 解释为明亮度。原图将记号写在图形内部，单字试排不含底框。','声线图')
    for q,s,label in [(837,3096,'明亮度'),(874,733,'粗糙声'),(912,753,'假声'),(941,975,'鼻音色')]:
        tag(227,'§14.8',q,s,label,'同页用不同字宽的尖括号。',True)
    tag(227,'§14.8',1488,2842,'歌唱','末页回指 §11.20。')
    for q in [1768,1802,1904,1934]:
        record(book,164,'§11.20',q,2842,'歌唱','图 14.9 后的正文再次确认这一记号。')


def editorial(book):
    # This is an outline lookup. Decoded é and Ç are never selection keys.
    hits=list(book.db.execute('select page,seq,obj,code,raw from evidence where doc=1 and sid=333 order by page,seq'))
    assert len(hits)==46 and len({r[2] for r in hits})==7
    for pg,q,obj,code,raw in hits:
        assert (raw,code)==('é',0xe9)
        book.add(pg,'章号 Ch',q,333,'章号缩写 · Ch','Ch','章号连字',
                 '本次提取为 é。保留 C 和 h 两个字母，只在此处开启可选连字。','dlig=1')
    # Other positions of the same extracted code in this batch are already
    # covered by the tone lists. Keep one or more examples per outline.
    for pg,q,s,label in [
        (146,1374,2777,'成音节例 · 下竖线 z 形'),(146,1665,1122,'普通话例 · 半低调'),
        (171,1941,201,'右单尖引号'),(183,3346,2960,'声调练习 · 半低平调'),
        (183,3357,2960,'声调练习 · 半低平调'),(189,317,2777,'英语例 · 下竖线 z 形'),
        (195,523,2777,'英语例 · 下竖线 z 形'),(204,1165,2960,'例句 · 半低平调形')]:
        record(book,pg,'复制值 Ç',q,s,label,'此处提取为 Ç。另见 #333 的 Ch 连字。','提取对照')
    matches=[(pg,q,s) for pg,q,s in book.db.execute(
        "select page,seq,sid from evidence where doc=1 and page>=146 and raw='Ç'")]
    assert len(matches)==10 and {s for pg,q,s in matches}=={2777,1122,201,2960}
    assert all((pg,q) in book.used for pg,q,s in matches)
    # Retain the figure label and category even for the two positions that
    # were already part of the tone tables.
    where={(pg,q) for pg,q,s in matches}
    for doc,pg,q,s,rid,part in book.parts:
        if (pg,q) in where:
            old=book.rows[rid-1]
            note=old[-1]
            if '提取为 Ç' not in note:
                note+='此处提取为 Ç。'
            book.rows[rid-1]=(*old[:-1],note)


def verify_phonics(book):
    start=len(book.parts)
    for section in (chapter11,phonation,micro,macro,para,editorial):
        section(book)
    seen=Counter((pg,q,s) for doc,pg,q,s,r,part in book.parts[start:] if pg>=146)
    rows=book.db.execute("""select page,seq,sid,subset,obj,code from evidence
        where doc=1 and page between 146 and 227 order by page,seq""")
    first={}
    total=Counter()
    selected=Counter()
    for pg,q,sid,subset,obj,code in rows:
        ch=11 if pg<168 else 12 if pg<194 else 13 if pg<218 else 14
        key=ch,sid
        first.setdefault(key,[pg,q,subset,obj,f'0x{code:02X}'])
        total[key]+=1
        selected[key]+=seen[pg,q,sid]
        if sid in WIDTHS or sid in BRACKETS:
            assert seen[pg,q,sid]==1,(pg,q,sid)
    assert sum(selected.values())==sum(seen.values())
    assert sum(n for (ch,s),n in selected.items() if s in WIDTHS or s in BRACKETS)==455
    assert set(WIDTHS|BRACKETS)<={s for pg,q,s in seen}
    with (OUT/'chapters11-14.tsv').open('w',encoding='utf-8-sig',newline='') as fp:
        writer=csv.writer(fp,delimiter='\t',lineterminator='\n')
        writer.writerow('chapter shape_id status source display_code in_main paints recorded_paints first_page first_seq first_subset first_obj first_byte'.split())
        for key in sorted(first):
            ch,s=key
            r=book.p.rows[s]
            cp=r['cp']
            assert (cp is None and r['status']=='outside') or (cp in book.cm and r['source']!='PDF'),r
            writer.writerow([ch,s,r['status'],r['source'],u(cp),int(cp in book.cm),total[key],selected[key],*first[key]])
    print('Chapters 11–14',len({s for ch,s in first}),'distinct forms,',
          len({s for pg,q,s in seen}),'with readings,',sum(seen.values()),'paints')

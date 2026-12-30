"""MAIN chapter 9 and plate 10.1. The prose and table are independent witnesses.
Coordinates, literal shape IDs and paint order only. Never use the extraction string.
"""
import csv
from collections import defaultdict,Counter
from charts import consonants
from components import CONSONANT_FORMS
from plan import OUT,u

# Boundary = (PDF page, first painting). 9.6 starts before the illustrations.
SECTIONS=[(69,925,3),(69,2797,4),(70,1499,5),(71,0,6),(72,1337,7),
 (73,16,8),(73,2863,9),(74,2887,10),(75,1567,11),(75,2839,12),
 (76,1814,13),(77,2026,14),(78,2042,15),(79,1118,16),(80,273,17),
 (80,2399,18),(81,2165,19),(82,3081,20),(83,1901,21),(84,30,22),
 (84,1203,23),(85,212,24),(85,1945,25),(86,346,26),(86,1617,27),
 (87,623,28),(87,1705,29),(88,0,30),(88,2195,31),(89,21,32),(89,2612,33)]
def section(page,q):
    return '§9.'+str(max(n for p,start,n in SECTIONS if (p,start)<=(page,q)))

# Meanings tied to these positions. In particular these are NOT defaults for
# a matching character elsewhere. Separators distinguish members in print.
GROUPS={
 69:{2271:'法语 · 硬腭半擦音',2310:'后硬腭圆唇近音',2395:'硬腭近音',2426:'后硬腭圆唇近音',
     2501:'龈后硬腭塞擦音与过度圆唇变体'},
 72:{302:'齿龈颤音 trill · 至少两次接触',350:'齿龈轻击音 tap · 一次接触',411:'齿龈闪音 flap · 向前扫过'},
 73:{689:'软腭化或小舌化齿龈鼻音另加圆唇的标记',751:'半软腭化或半小舌化齿龈鼻音',
     649:'软腭化或小舌化齿龈鼻音',844:'软腭化或小舌化齿龈鼻音',991:'齿鼻音 · 宽式沿用 n',997:'齿鼻音 · 专用形',
     1221:'齿龈化唇齿鼻音',1713:'较强的唇齿鼻音',2024:'齿与双唇同时闭塞的鼻音',
     2051:'齿龈与双唇同时闭塞的鼻音',2132:'龈后与双唇同时闭塞的鼻音',
     2541:'双唇化齿或齿龈鼻音',2631:'兼腭化的双唇化齿或齿龈鼻音',
     3060:'龈后硬腭鼻音 · 通用形',3066:'龈后硬腭鼻音 · 专用形',3093:'龈后软腭鼻音 · 通用形',3099:'龈后软腭鼻音 · 专用形'},
 74:{86:'小舌化硬腭鼻音',324:'前软腭鼻音 · 宽式沿用 ŋ',375:'咽化小舌鼻音',420:'圆唇鼻音 · 软腭、小舌、咽化小舌',
     520:'唇齿化双唇鼻音',551:'唇齿化齿龈鼻音',579:'唇齿化软腭鼻音',
     840:'半鼻音 · 正文 provelar',1047:'半鼻音 · 硬腭',1581:'硬腭半鼻音的鼻化近音变体',
     1723:'软腭区半鼻音的鼻化近音变体',2112:'半鼻音的双唇变体',2145:'半鼻音的唇齿变体',
     2228:'鼻化的齿龈近音',2240:'鼻化的轻击音',2289:'鼻化的齿或齿龈半擦音',2356:'龈后半鼻音',
     2360:'龈后半鼻音的变体',2621:'清化附标',2632:'鼻音清化 · 附加圆圈',2646:'全清鼻音 · 独立字形',
     2861:'强鼻音 · 竖线附标'},
 75:{136:'齿与双唇同时闭塞的塞音',162:'齿龈与双唇同时闭塞的塞音',225:'双唇近音 · 形近对照',
     255:'双唇与龈后同时闭塞的塞音',281:'唇与舌尖塞音',363:'齿塞音 · t d',383:'齿龈塞音 · 英语例',
     683:'齿塞音 · t d',986:'齿龈塞音',1026:'作者指出的英语齿龈音误记',1061:'齿塞音',1768:'小舌化硬腭塞音',
     1803:'后硬腭塞音 · 宽式',1945:'圆唇前硬腭塞音',2091:'前软腭塞音 · 宽式',
     2597:'喉塞音',2627:'圆唇喉塞音',2664:'腭化喉塞音',2694:'小舌化喉塞音'},
 76:{1298:'齿或齿龈前部的缝形擦音',1461:'沟形擦音 · 宽式',1467:'齿与齿龈间的沟形擦音',
     2400:'圆唇小舌化唇齿擦音',2425:'舌背前部与齿的缝形擦音',2592:'齿间或 pro-dental 擦音',2633:'齿间音的常用简写',
     3275:'齿与齿龈间的沟形擦音 · 简写'},
 77:{109:'齿龈沟形擦音 · 突唇',280:'软腭擦音 · 融合弧线',325:'软腭擦音 · 独立圆唇弧线',
     612:'缝形擦音对照',646:'沟形擦音对照',752:'齿龈缝形擦音兼轻击',914:'齿沟形半擦音',
     1283:'软腭化舌尖硬腭沟形擦音',1329:'圆唇软腭化舌尖硬腭沟形擦音',
     1551:'龈后前软腭沟形擦音',1593:'龈后前软腭沟形擦音 · 突唇',1617:'龈后前软腭沟形擦音 · 过度圆唇',
     1705:'龈后软腭沟形擦音 · 过度圆唇',1876:'龈后硬腭沟形半擦音',1915:'突唇龈后硬腭沟形半擦音',
     2150:'小舌化硬腭擦音',2328:'硬腭半擦音',2571:'软腭擦音 · 融合弧线',2797:'前软腭擦音 · 宽式',
     3120:'喉半擦音'},
 78:{328:'唇齿缝形半擦音',343:'齿缝形半擦音',359:'硬腭缝形半擦音',373:'软腭缝形半擦音',395:'圆唇软腭缝形半擦音',
     422:'齿沟形半擦音',443:'龈后沟形半擦音',469:'龈后硬腭沟形半擦音',505:'突唇龈后硬腭沟形半擦音',
     524:'前硬腭沟形半擦音',587:'后硬腭圆唇半擦音',608:'前软腭半擦音',1361:'普通擦音 · 与擦颤音对照',
     2398:'塞擦音 · 单个音段',2418:'塞音 · 时长对照',2424:'擦音 · 时长对照',2998:'抬高舌尖的变体',
     3158:'过度圆唇龈后硬腭塞擦音',3180:'抬高舌尖的过度圆唇变体'},
 79:{72:'长塞擦音 · 整个符号重复',709:'长塞擦音 · 专用同部位塞音在先',1300:'普通 t d · 下文的反例',
     1341:'反例 · 普通塞音加完整塞擦音',1510:'反例 · 两个独立音段',2160:'单符号塞擦音',
     2199:'普通塞音对照',2210:'普通擦音对照',2268:'假设的其他单符号',2586:'唇部塞音',2606:'舌前部塞音',
     2631:'舌后部塞音',2904:'塞擦音 · 合写',3374:'作者较少推荐的合写形式'},
 80:{75:'作者推荐的塞擦音单符号',195:'反例 · 分写的双字母',240:'反例 · 分写的双字母',
     1915:'齿沟形塞擦音',2310:'齿龈缝形塞擦音兼轻击',2344:'齿龈缝形塞擦音兼颤动',
     2497:'圆唇软腭化齿龈塞擦音',2904:'龈后前软腭塞擦音',2944:'突唇龈后前软腭塞擦音',
     2968:'过度圆唇龈后前软腭塞擦音',3056:'过度圆唇龈后软腭塞擦音',3147:'圆唇前硬腭塞擦音'},
 81:{36:'突唇龈后硬腭塞半擦音',182:'小舌化硬腭塞擦音',230:'前软腭塞擦音 · 宽式',
     496:'齿龈塞擦音兼轻击',517:'齿龈塞擦音兼颤动',562:'小舌塞擦音兼颤动',588:'圆唇小舌塞擦音兼颤动',
     932:'齿龈边塞擦音',962:'齿边塞擦音',986:'龈后边塞擦音',1006:'前硬腭边塞擦音',
     1047:'龈后硬腭边塞擦音',1066:'硬腭边塞擦音',1081:'软腭边塞擦音',1100:'小舌边塞擦音',
     1290:'缝形塞半擦音 · 第二部分为半擦音',1324:'沟形塞半擦音 · 第二部分为半擦音',
     1919:'缝形半塞擦音 · 第一部分上标',1949:'沟形半塞擦音 · 第一部分上标',2930:'圆唇前硬腭近音',2975:'圆唇硬腭近音'},
 82:{36:'小舌化硬腭近音',63:'前软腭近音',268:'后硬腭近音',299:'圆唇后硬腭近音',314:'provelar 近音',
     338:'圆唇 provelar 近音',419:'官方称唇腭近音',437:'官方称软腭近音',482:'作者称圆唇后硬腭近音',
     497:'作者称 provelar 近音',539:'对应的元音',1465:'喉近音 · 中间发声态',1566:'双唇半近音',
     1583:'齿半近音',1874:'零音示例',2040:'硬腭半近音',2059:'前软腭半近音',2079:'provelar 半近音',
     2128:'圆唇后硬腭半近音',2158:'圆唇前软腭半近音',2184:'圆唇软腭半近音',2910:'硬腭半近音',
     2931:'圆唇软腭半近音',3031:'硬腭半近音',3064:'圆唇软腭半近音',3247:'边音 · 与边化近音对照'},
 83:{1021:'小舌化齿龈边化近音',1470:'唇齿化圆唇龈后边化近音',1724:'龈后化前软腭半近音',
     1768:'小舌及龈后化软腭半近音',1861:'强边化近音',2367:'齿龈颤音 trill',2504:'齿颤音 · 与齿龈颤音同形',
     2602:'软腭化或小舌化齿龈颤音',2671:'舌尖龈后颤音 trill',2936:'齿龈擦轻击音'},
 84:{79:'齿龈轻击音 tap',190:'齿轻击音 · 与齿龈轻击音同形',275:'软腭化或小舌化齿龈轻击音',
     654:'齿龈闪音 flap',681:'舌尖龈后闪音 flap',717:'前硬腭闪音 flap',760:'齿龈闪音 flap',785:'边化齿龈闪音',
     983:'颤音、轻击音、闪音 · 清浊成对',1086:'强音 · 竖线',1139:'强齿龈颤音 · 力度',1169:'长齿龈颤音 · 时长',
     1177:'颤音与轻击音的先后顺序',1794:'半软腭化齿龈边音',1821:'小舌化齿龈边音',1934:'前硬腭边音或龈后硬腭边音',
     1994:'龈后硬腭边音 · 专用形',2129:'圆唇边音',2281:'小舌化齿龈单侧边音',2676:'与半边音对应的近音',
     2696:'硬腭半边音',2711:'前软腭半边音',2726:'软腭半边音',2780:'圆唇软腭半边音',2796:'边化软腭音',
     2869:'软腭边音',3129:'软腭化齿龈边音',3160:'半软腭化齿龈边音'},
 85:{55:'齿龈半边音',140:'清边音系列',190:'强边音系列',1681:'元音字形记忆用例',1878:'前圆唇元音',
     1898:'近音',1934:'德文带分音符的字母',1942:'元音符号'},
 86:{510:'双层 g · 正文字母',623:'单层 ɡ · 音标',677:'字形来源对照',699:'单层 ɡ · 音标',
     736:'字形比较',1090:'卷舌近音示例',1191:'硬腭塞音',1239:'浊硬腭塞音 · 作者的斜体形',1278:'字形来源对照',
     1291:'字形来源对照',1496:'浊硬腭塞音',2463:'字形对照',2569:'塞擦音 · 字形对照',3122:'硬腭擦音',
     3133:'硬腭近音',3318:'硬腭化附标',3373:'前硬腭系列'},
 87:{233:'按形体另行配对的设想',245:'按形体另行配对的设想',665:'作者列入双唇近音',674:'作者列入前咽近音',
     679:'作者列入喉近音',1085:'前咽近音',1123:'喉塞音',1212:'咽近音',1336:'易混对照 · 喉塞音与前咽近音',
     1898:'官方 IPA 边擦音',1921:'作者选用的边擦音',2043:'边擦音用例',2150:'威尔士语边擦音变体',
     2343:'官方 IPA 浊边擦音',2354:'历史印形',2424:'历史说明中的单字母',2431:'历史说明中的单字母'},
 88:{78:'官方 IPA 近音',140:'官方 IPA 近音',195:'官方 IPA 其他符号',360:'硬腭、后硬腭圆唇、provelar、软腭圆唇近音',
     462:'对应的元音',808:'双唇颤音',868:'齿龈颤音',908:'小舌颤音',1048:'齿龈轻击音',
     1252:'西班牙语 · 轻击在前',1266:'意大利语 · 轻击在后',1379:'官方 IPA 的龈后音 · 作者分析为 flap',
     1552:'作者选用的龈后闪音 flap',1564:'旧符号的混用示例',1628:'近音对照',1656:'卷舌近音对照',
     1755:'英式发音示例',1774:'美式发音示例',2037:'作者使用的舌尖龈后颤音 trill',2058:'舌尖硬腭颤音 trill',
     2423:'官方 IPA 软腭边音',2490:'软腭化齿龈边音',2530:'作者选用的软腭边音',2569:'作者保留给小舌边音的字形'},
 89:{678:'延长鼻音练习',692:'清鼻音练习',758:'插入塞音',820:'清音交替练习',896:'浊音交替练习',
     1318:'元音练习',1328:'近音练习',1969:'软腭边音',2011:'硬腭边音',2157:'硬腭边音',2191:'软腭塞音',
     2239:'边音对照',2418:'软腭边塞擦音',2482:'软腭边擦音',2540:'软腭边音',2758:'齿龈颤音与轻击音',
     2767:'小舌系列',2780:'近音对照',2843:'齿龈颤音',2849:'小舌颤音',2915:'清颤音练习'},
 90:{1098:'边化轻击音',1112:'齿龈边音',1119:'齿龈轻击音',1319:'齿龈边音',1360:'齿龈轻击音',
     1776:'边音对照',1782:'近音对照',1803:'齿龈边音',1810:'齿龈轻击音',2202:'非重读音节的轻击音'}
}

# Notes refer only to the cited observation. A second source can disagree.
COMMENTS={
 (73,2051):'本段称 alveolar–bilabial。图 10.1 在 dental–bilabial 栏使用此形。',
 (74,840):'正文称 provelar，图 10.1 的同形落在 velar 栏，保留两处。',
 (75,363):'作者把普通 t d 留给齿音。对照同页序号 383。',
 (75,383):'作者为齿龈音另设字形。不能一律写成普通 t d。',
 (75,1026):'本句批评英语齿龈塞音沿用齿音字母，保留原文对照。',
 (75,1945):'本段称 prepalatal rounded。图 10.1 此形置于 bilabialized prepalatal 栏。',
 (77,752):'正文写 tap。图 10.1 用另外的 #1852、#1853 表示齿龈擦颤音。',
 (78,2398):'见 §9.16 的分写反例。勿把字面相邻的两个字母都合并。',
 (79,72):'重复整个单符号。对照同页 709 起的特殊写法。',
 (79,709):'前一个字形只标同部位闭塞。对照同页 72 起的重复写法。',
 (81,2930):'正文称 prepalatal rounded。查同形时请同时核对总表中是否另列。',
 (82,63):'前软腭的正文例，保留本页字形。',
 (83,1021):'正文称 uvularized。图 10.1 同形在 velarized alveolar 栏。',
 (84,1139):'竖线指力度。与同页 1169 的时长及 1177 的音段次序分开。',
 (84,2726):'正文指软腭半边音。图 10.1 在 velarized alveolar 栏使用此形。',
 (88,1379):'官方 IPA 对照段。不要套用本页 2037 的作者读法。',
 (88,2037):'同页 1379 是官方 IPA 对照。作者另用 #1051 表示龈后闪音。',
 (88,2423):'同一印形在 canIPA 另有所指。参见本页 2569。',
 (88,2569):'同页 2423 是官方 IPA 对照。作者的软腭边音另见 #1001。'}
DIFFERENT={(73,2051),(74,840),(75,1945),(83,1021),(84,2726),(88,1379),(88,2037),(88,2423),(88,2569)}
# The figure's symbols are independent painting operations, without brackets.
FIGURES={
 '9.1':[
 ('双唇近音',[757,759]),('双唇鼻音与塞音',[625,628,630]),('圆唇双唇音',[683,686,688]),
 ('唇齿音',[619,622,624]),('唇齿近音',[762]),('突唇',[666,668,671,673]),('过度圆唇',[704,706,709,711]),
 ('软腭圆唇近音与元音',[729,732]),('龈后硬腭',[712,715,718,720]),('硬腭近音与元音',[725,728]),
 ('双唇化前硬腭',[746,748,751,753]),('齿塞音',[680,682]),('齿龈边音',[618]),
 ('齿龈鼻音与塞音',[674,677,679]),('齿龈颤音',[631]),('齿及前硬腭沟形音',[639,641,644,646,649,651,654,656]),
 ('齿龈轻击音',[632]),('硬腭边音',[633]),('硬腭鼻音与擦音',[634,637]),('软腭音',[658,660,663,665]),
 ('唇部矢状图',[737,739,740,744,742])],
 '9.2.1':[('舌面成沟',[841,844,847,850,853,856]),('舌面平展',[858,861,864,867,870,873]),
          ('双侧边音',[882,886]),('单侧边音',[880]),('有摩擦的单侧边音',[875,878])],
 '9.2.2':[('齿缝形擦音',[900,903]),('齿沟形擦音',[905,908]),('龈后硬腭擦音',[909,912]),
          ('齿缝形塞擦音',[913,916]),('齿沟形塞擦音',[918,921]),('龈后硬腭塞擦音',[922,925]),
          ('齿龈塞音',[888,891]),('齿龈边音',[892]),('单侧边音',[893]),('有摩擦的单侧边音',[895,898])],
 '9.2.3':[('齿龈颤音 trill',[724,2585]),('齿龈轻击音 tap',[734,2586]),('齿龈闪音 flap',[748,2594])]}
MANNERS='半鼻音 鼻音 塞音− 塞音+ 缝形塞擦音− 缝形塞擦音+ 沟形塞擦音− 沟形塞擦音+ 缝形擦音− 缝形擦音+ 沟形擦音− 沟形擦音+ 近音− 近音+ 边化近音 颤音 擦颤音− 擦颤音+ 轻击音 闪音 边音 边擦音− 边擦音+ 单侧边音 半边音 边化轻击音'.split()
def cell_key(c):
    return c['place_code']+'/'+('3–4' if c['sid'] in ([480],[1750]) else str(c['row']))
def cell_name(c):
    manner='塞音 · 跨清浊行' if c['sid'] in ([480],[1750]) else MANNERS[c['row']-1]
    return c['place']+' · '+manner

def brackets(book,page):
    # Nested [[...]] for the more specific alternative. Split only on the
    # printed comma and semicolon. Retain adjacent symbols in a single record.
    depth=int(page==81)
    group=[];double=False
    for q,(sid,*_) in book.pages[page].items():
        if sid==309:
            depth+=1
            if depth==2: double=True
            assert depth<=2
        elif sid==314:
            assert depth>0,(page,q)
            depth-=1
            if not depth:
                if group:yield group,double
                group=[];double=False
        elif depth:group.append((q,sid))
    if page==80:
        assert depth==1 and group==[(3239,1955),(3240,206)]
        yield group,False
    else:assert depth==0,(page,depth)
def split(group):
    unit=[]
    for q,s in group:
        if s in (206,249):
            if unit:yield unit
            unit=[]
        else:unit.append((q,s))
    if unit:yield unit

def verify_phones(book):
    pages=book.pages
    cells=consonants(book.db,book.p)
    keys={};where=defaultdict(dict)
    for c in cells:
        k=cell_key(c)
        assert keys.setdefault(k,c['sid'])==c['sid']
        for s in c['sid']:
            if s not in (1479,1480):where[s][k]=cell_name(c)
    assert len(cells)==603 and len(keys)==567 and len(where)==572
    start=len(book.rows)
    def put(pg,ref,qs,label,note='',kind='',codes='',use_forms=True):
        ids=[pages[pg][q][0] for q in qs]
        s=ids[0];features=''
        if len(ids)==1:
            cp=book.p.rows[s]['cp']
            if s in CONSONANT_FORMS and use_forms:
                codes=CONSONANT_FORMS[s];features='ss02=1'
                kind=kind or '附标组合'
                note+=' 仅按印形组合，可用 '+u(cp)+' 直接输入。'
            elif not codes and cp in book.cm:
                codes=chr(cp)
                kind=kind or '原形码'
            elif not codes:
                kind='仅校样' if cp else '仅定位'
        else:kind=kind or '部件组'
        book.add(pg,ref,qs,ids,label,codes,kind or '对照',note.strip(),features)
    put(70,'§9.5',[1731],'基本或典型辅音 · 双下线','空位示范，实际附在底字下。','附标','\u0333')
    for q,c in [(1934,'t'),(1937,'s')]:
        put(70,'§9.5',[q],c+' 下点 · 清辅音弱化','对照 §8.11 元音的下点。')
    for q,label in zip((1986,1988,1991,1994,1997,2000,2003),
                       'x降低 β降低 β升高 近音升高 w升高 后移 前移'.split(),strict=True):
        put(70,'§9.5',[q],'位移示例 · '+label)
    for q in [2120,2123,2126,2129]:
        s=pages[70][q][0]
        put(70,'§9.5',[q],'斜向位移 · '+{1032:'前上',1033:'前下',1034:'后上',1035:'后下'}[s],
            '小写位移符放在音标之后。')
    for qs in [(2252,2258,2261,2264,2267,2271,2274,2277,2280),(2459,2656,3049,3061,3066,3209,3212,3215,3218)]:
        for i,q in enumerate(qs):
            assert pages[70][q][0]==1481+i
            put(70,'§9.5',[q],'位移方框 · '+'基准 上 下 前 后 前上 后下 前下 后上'.split()[i],
                '相对典型位置。上为更紧，下为更松。')
    for ref,rows in FIGURES.items():
        pg=72 if ref=='9.2.3' else 71
        for title,qs in rows:
            for q in qs:put(pg,ref,[q],title)
    # Explicit editorial annotations take precedence over inferred labels.
    for pg,annotations in GROUPS.items():
        seen=set()
        for group,double in brackets(book,pg):
            first=group[0][0]
            seqs=[q for q,s in group];ids=[s for q,s in group]
            ref=section(pg,first)
            if (pg,first) in ((72,724),(72,734),(72,748)):continue
            if (pg,first) in ((80,3239),(81,0)):
                put(pg,ref,[first],'龈后硬腭塞半擦音 · '+('清' if pg==80 else '浊'),
                    '清浊一对跨 PDF 第 80、81 页。')
                continue
            if pg==74 and first in (1915,1948):
                for q,s in group:
                    if s in (1684,1685):put(pg,ref,[q],'弱音节中的半鼻音 · '+('双唇' if s==1684 else '齿龈'))
                continue
            if pg==76 and first in (1223,1263):
                put(pg,ref,[seqs[1]],'thing 的缝形擦音' if first==1223 else 'sing 的沟形擦音')
                continue
            if first not in annotations and len(ids)>1 and any(a not in (206,249) and b not in (206,249) for a,b in zip(ids,ids[1:])):
                assert pg>=85,(pg,first,ids)
                put(pg,ref,seqs,'发音练习' if pg>=89 else '例词转写','整段保留，不逐字推断。','例词')
                continue
            if first in annotations:seen.add(first)
            units=list(split(group))
            for j,part in enumerate(units):
                qs,ss=zip(*part);sid=ss[0]
                name=annotations.get(first)
                note=COMMENTS.get((pg,first),'')
                if not name:
                    if len(where[sid])==1:
                        name='同形查表 · '+next(iter(where[sid].values()))
                    elif len(where[sid])>1:
                        name='多格同形 · 待按语境细分'
                    else:
                        name='记忆用例' if pg in (85,86) else '原书举例'
                if double:note='双括号内的精细写法。'+note
                if len(units)>1:name+=f' · {j+1}/{len(units)}'
                if len(ss)==1 and sid in where:note+=' 图 10.1 列/行 '+'、'.join(where[sid])+'。'
                kind='异读' if (pg,first) in DIFFERENT else ''
                if (pg,first)==(84,1169):put(pg,ref,qs,name,note,'对照','rː')
                elif (pg,first)==(84,1177):put(pg,ref,qs,name,note,'对照',['rɾ','ɾr'][j])
                else:put(pg,ref,qs,name,note,kind)
        assert set(annotations)==seen,(pg,set(annotations)-seen)
    examples=defaultdict(list)
    for row in book.rows[start:]:
        for sid in set(map(int,row[6].split())):
            if sid in where:examples[sid].append(row)
    with (OUT/'consonants.tsv').open('w',encoding='utf-8-sig',newline='') as fp:
        w=csv.writer(fp,delimiter='\t',lineterminator='\n')
        w.writerow('page printed_page col_row place manner seq shape_ids in_main style parallels chapter9_readings missing_shapes'.split())
        pending=defaultdict(list)
        repeated=set()
        for c in cells:
            pg,qs,ids=c['page'],c['seq'],c['sid']
            k=cell_key(c)
            target=[s for s in ids if s not in (1479,1480)]
            style='括号' if len(ids)==3 else '并列' if len(ids)==2 else '跨行' if '–' in k else '单形'
            assert style!='括号' or (ids[0],ids[-1])==(1479,1480)
            if k in repeated:style+=' · 跨页复列'
            repeated.add(k)
            refs=[f'#{s} '+' '.join(f'{r[2]}/{r[5].split()[0]}' for r in examples[s]) for s in target if s in examples]
            peers=sorted(set().union(*(set(where[s]) for s in target))-{k})
            note=style+'。'
            if peers:note+=' 同形另见列/行 '+'、'.join(peers)+'。'
            if refs:note+=' 第 9 章同形见 PDF 页/序号 '+', '.join(refs)[:150]+('…' if len(', '.join(refs))>150 else '')+'。'
            if c['overprints']:note+=' 另有原位重印序号 '+pack(c['overprints'])+'。'
            cps=[book.p.rows[s]['cp'] for s in ids]
            absent=[s for s,cp in zip(ids,cps) if cp not in book.cm]
            for s in absent:pending[s].append((pg,k,qs[ids.index(s)],c['place'],c['manner']))
            if absent:note+=' 主版缺形 '+'、'.join('#'+str(s) for s in absent)+'。'
            multi=len(ids)>1
            if len(ids)==2:note+=' 同格列出两个字形，分别查阅。'
            text=''.join(map(chr,cps)) if multi and not absent else ''
            put(pg,'10.1',qs,k+' · '+cell_name(c),note,('并列' if len(ids)==2 else '括号') if multi else '',text)
            row=book.rows[-1]
            w.writerow([pg,row[3],k,c['place'],c['manner'],pack(qs),pack(ids),row[12],style,pack(peers),' | '.join(refs),pack(absent)])
    # An index of further sightings, not an interpretation of the later plates.
    with (OUT/'consonant-gaps.tsv').open('w',encoding='utf-8-sig',newline='') as fp:
        w=csv.writer(fp,delimiter='\t',lineterminator='\n')
        w.writerow('shape_id study_code col_row place manner plate_page_seq hits_95_145 page_seq_95_145'.split())
        n=0
        spots=defaultdict(list)
        for s,pg,q in book.db.execute('select sid,page,seq from evidence where doc=1 and page between 95 and 145 order by page,seq'):
            if s in pending:spots[s].append(f'{pg}/{q}')
        for s,rows in sorted(pending.items()):
            assert book.p.rows[s]['source']=='PDF'
            pg,k,q,place,manner=rows[0]
            assert all(row[1]==k for row in rows)
            w.writerow([s,u(book.p.rows[s]['cp']),k,place,manner,
                        pack(f'{a}/{q}' for a,_,q,_,_ in rows),len(spots[s]),pack(spots[s])])
            n+=bool(spots[s])
        assert not pending and n==0
    added=book.rows[start:]
    assert {int(r[6]) for r in added if r[10]=='ss02=1'}==set(CONSONANT_FORMS)
    assert len(examples)==443
    assert len(added)==1983
    chapter=[r for r in added if r[2]<=90]
    assert len(chapter)==1380 and all(r[12] for r in chapter)
    assert sum(r[12] for r in added if r[4]=='10.1')==603
    for page,q,s in [(70,2000,1632),(70,2003,1633),(73,2051,1654),(74,840,1674),
                    (75,363,278),(75,383,345),(75,1945,1740),(80,3239,1955),(81,0,1956),
                    (83,1021,2075),(84,1139,2107),(84,2726,680),(88,1379,477),
                    (88,2037,477),(88,2423,658),(88,2569,658)]:
        assert pages[page][q][0]==s and (page,q) in book.used
    print('MAIN 9 + 10.1',len(added),Counter(r[8] for r in added),'shared shapes',len(examples))
def pack(values):
    return ' '.join(map(str,values))

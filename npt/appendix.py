"""Occurrence-level checks for MAIN, appendix to ch. 10 (pp. 206–219)."""
import csv
from plan import OUT, HALF_ROWS
from appendix_draw import WIDTHS

APICAL = '前伸齿 齿 齿与齿龈间 齿龈 齿龈后部 龈后 龈后偏后 舌尖硬腭'.split()
DORSAL = '前硬腭 硬腭 后硬腭 前软腭 provelar 软腭 软腭化齿龈'.split()
NOTES = {
    '1':'依舌面沟槽深度比较。中行的清音 #2719 与图 10.9.2 的 #2721 折笔不同，浊音同为 #2720。',
    '2':'上行沟形，下行半沟形。图中斜线分隔清浊两音。',
    '3':'前两组为半沟形擦音，后两组为相应塞擦音。按图上位置从左向右读。',
    '4':'§10.9.3 正文举例五种，配图另列前伸齿与两处过渡部位。',
    '5':'§10.9.4 分别比较无沟、沟形及突唇的塞擦音。只列清音。',
    '6.1':'比较八个部位的沟形擦音。只列清音。',
    '6.2':'比较八个部位的沟形半擦音。只列清音。',
    '6.3':'上行为动态近音，下行为半近音。斜线分隔清浊两音。',
    '7':'以图中实际列位为准，空格不补。近音和半近音选动态形式，表下以高元音对照。',
    '8':'同属齿龈附近的发音，须结合箭头、舌尖位置及舌侧接触辨别。',
    '9':'舌面横截面图。标签列出类内示例，不以轮廓相似合并。',
    '10':'舌面横截面图。星号区分按比例及按齿列判定的两类，斜线分隔清浊两音。',
    '11':'腭接触图下或图中的符号，按印刷行及行内顺序。与图 10.9.2 对读时注意折笔的不同。',
    '12':'对照图 8.3 的槽位。原图中的圆括号另存于页图。',
    '13':'腭接触图标出不圆唇、半圆唇、圆唇三式，与图 8.3 和 8.10 分别核对。',
    '14':'唇形图和下方七幅口腔图。方向箭头属于图示。第四排可与图 10.9.18 对读。',
    '15':'不圆唇元音及对应的动态和较静态形式。右列双括号里的上、下附标按位置成组保留。',
    '16':'圆唇元音及对应的动态和较静态形式。右列双括号里的上、下附标按位置成组保留。',
    '17':'图依次比较擦音、半擦音、近音和半近音。下半部第三列有两个空位。',
    '18':'四组唇形依图面位置从左向右。右端分两行排印。与图 10.9.14 相应位置核对。',
}

def verify_appendix(book):
    p=book.p
    start=len(book.rows)
    rows=[]
    def put(pg,fig,group,label,note='',kind='原形码',text=None,features=''):
        ref=fig if fig.startswith('§') else '10.9.'+fig
        q,s=zip(*[(r[0],r[1]) for r in group])
        if text is None:
            assert len(s)==1 and p.rows[s[0]]['cp'] in book.cm,(ref,label,s,q)
            text=chr(p.rows[s[0]]['cp'])
        book.add(pg,ref,q,s,label,text,kind,note or NOTES.get(fig,''),features)
        rec=book.rows[-1]
        rows.append([rec[0],ref,pg,rec[5],rec[6],rec[7],rec[11],kind,rec[9],rec[10],rec[-1]])

    def band(pg,y,lo=0,hi=598,dy=3,skip=(206,249,267)):
        return sorted((r for r in book.area(pg,lo,hi,y-dy,y+dy) if r[1] not in skip),key=lambda r:(r[2],r[0]))

    def many(pg,fig,items,labels):
        assert len(items)==len(labels),(fig,len(items),len(labels),[r[1] for r in items])
        for r,label in zip(items,labels):
            put(pg,fig,[r],label)
    def pair(labels):
        return [nm+' · '+v for nm in labels for v in ('清音位','浊音位')]

    for y,name in zip([529,480,432],['无沟','半沟形','沟形']):
        many(132,'1',band(132,y,248),pair([name+'齿擦音']))
    for y,name in [(279,'沟形'),(235,'半沟形')]:
        many(132,'2',band(132,y),pair([k+name+'擦音' for k in ['齿','齿与齿龈间','齿龈','龈后']]))
    many(132,'3',band(132,78),pair(['半沟形擦音一','半沟形擦音二','半沟形塞擦音一','半沟形塞擦音二']))
    many(133,'4',band(133,344)+band(133,300),[k+'塞音' for k in APICAL])
    many(134,'5',sum((band(134,y) for y in (697,652,607)),[]),
         '前伸齿 齿 齿龈 龈后硬腭低舌尖 龈后硬腭高舌尖 前硬腭 突唇一 突唇二 竖向唇化'.split())
    for ref,y1,y2 in [('6.1',396,351),('6.2',257,213)]:
        many(134,ref,band(134,y1)+band(134,y2),APICAL)
    for y,manner in [(120,'近音'),(75,'半近音')]:
        many(134,'6.3',band(134,y),pair([k+manner for k in APICAL[1:5]]))

    columns=DORSAL+['圆唇'+k for k in DORSAL]+['小舌化圆唇软腭']
    for y,manner in [(487,'擦音'),(468,'半擦音'),(449,'近音'),(429,'半近音'),(411,'半边音'),(393,'高元音')]:
        used=set()
        for r in band(135,y,218,490,3,(1479,1480)):
            x=r[2]+r[4]*p.shapes[r[1]]['width']/2000
            col=round((x-225-(2 if x>342 else 0))/17.9)
            assert 0<=col<15 and col not in used,(r,col)
            used.add(col)
            label=columns[col]+' · '+manner if y!=393 else '高元音 · '+p.vowels[r[1]][1]
            put(135,'7',[r],label)
    many(135,'8',sum((band(135,y) for y in (162,117,72)),[]),
         '颤音 轻击音 闪音 轻击边音 边化轻击音 边化闪音 边音 单侧边音 半轻击音 近音 边化近音 半边音'.split())

    def row(pg,fig,y,n,tag,dy=3,skip=(206,249,267)):
        items=band(pg,y,dy=dy,skip=skip)
        many(pg,fig,items,[f'{tag} · 第 {j+1} 形' for j in range(n)])
    for i,(y,n) in enumerate([(513,8),(449,16)],1):
        row(136,'9',y,n,f'舌面横截面第 {i} 行')
    for i,(y,n) in enumerate([(286,16),(218,28),(144,16),(72,28)],1):
        row(136,'10',y,n,f'舌面横截面第 {i} 行')
    for i,(y,n) in enumerate([(621,20),(559,18),(487,18),(419,18),(348,18),(278,10),(220,9)],1):
        row(137,'11',y,n,f'腭接触图第 {i} 行',10)
    # Confirm each actual ID, not just the number of symbols in each band.
    for i,(y,z) in enumerate(zip((667,651,634,617,599,584),(464,402,338,274,211,147))):
        cells=band(138,y,120,370,3,(1479,1480))
        triple=band(138,z)
        assert len(cells)==10 and len(triple)==15
        for j,r in enumerate(cells):
            slot='ABCDEF'[i]+str(j)
            assert p.vowels[r[1]][1]==slot
            put(138,'12',[r],'元音格 '+slot)
        for j in range(5):
            group=triple[j*3:j*3+3]
            assert [r[1] for r in group]==[cells[j][1],HALF_ROWS[i][j],cells[j+5][1]]
            for r,tag in zip(group,['不圆唇','半圆唇','圆唇']):
                label='腭接触图 '+str(i+1)+' 行 '+str(j+1)+' 列 · '+tag
                if tag=='半圆唇':
                    base=chr(p.vowels[group[0][1]][0])
                    put(138,'13',[r],label,kind='半圆唇',text=base+chr(0x032e),features='ss01=1')
                else:
                    put(138,'13',[r],label)

    for y,n,tag in [(702,10,'唇形第一行'),(655,6,'唇形第二行'),(610,12,'唇形第三行'),
                    (493,8,'唇形第五行'),(446,11,'唇形第六行'),(396,4,'口腔图上行'),(347,3,'口腔图下行')]:
        row(139,'14',y,n,tag,5)
    def lips(pg,fig,y,left,right):
        items=band(pg,y,left,right,4)
        many(pg,fig,items,[f'唇形对比 · 第 {j+1} 形' for j in range(len(items))])
        return [r[1] for r in items]
    x=lips(139,'14',546,65,345)
    y=lips(145,'18',355,65,390)
    assert x==y and len(x)==13
    assert lips(139,'14',556,425,532)==lips(145,'18',364,401,532)
    assert lips(139,'14',546,425,532)==lips(145,'18',355,401,532)
    many(139,'14',band(139,556,350,414),pair(['唇形第四行 · 擦音','唇形第四行 · 塞擦音']))

    for pg,fig,ys in [(140,'15',[535,488,439,392,343,295,248,200,152,104]),
                      (141,'16',[505,457,409,361,312,264,216,169,120,72])]:
        for j,y in enumerate(ys):
            line=band(pg,y)
            label=f'第 {j+1} 行 · '
            many(pg,fig,line,[label+z for z in ['元音','动态形式','较静态清音','较静态浊音']])
            marks=band(pg,y+19,330,410,11,(309,314,206))
            assert len(marks)==6 and [v[1] for v in marks].count(line[0][1])==2,(pg,j,marks)
            for block,tag in [(marks[:3],'清音'),(marks[3:],'浊音')]:
                assert len({r[1] for r in block})==3
                put(pg,fig,block,label+tag+' · 元音与上下附标',
                    NOTES[fig]+' 三笔位置重叠，保留原页，不把绘制顺序当作组合输入。','附标叠印','')
    for j,y in enumerate((394,349,305,260,206,161,116,72)):
        names=['擦音','半擦音','近音','半近音']
        items=band(142,y,dy=6)
        tags=[names[j%4]+f' · 第 {j+1} 行第 {col+1} 列' for col in range(4) if not (j in (5,7) and col==2)]
        many(142,'17',items,pair(tags))

    def examples(pg,ref,qs,name,note):
        for j,q in enumerate(qs):
            sid=book.pages[pg][q][0]
            put(pg,'§10.9.'+ref,[(q,sid)],name+' · '+str(j+1),note)
    examples(133,'2',[650,653,656,659,662,665],'德语鼻音','按正文列出的六个常规例项定位。')
    examples(133,'2',list(range(813,829,3)),'德语成音节鼻音','正文的六个常规写法。')
    examples(133,'2',list(range(853,878,3))+[896],'成音节鼻音特殊写法','前九项和另加的一项。')
    examples(133,'3',[1526,1527],'马拉雅拉姆语例词斜体拼写','两个字符来自 AgensItalic，在音标括号外。不要按复制值 9 输入。')
    for j,qs in enumerate([(1905,1906,1907),(1910,1911,1912),(1915,1916),
                           (1965,1966),(1969,1970),(1973,1974),(2019,2020),(2144,)]):
        group=[(q,book.pages[143][q][0]) for q in qs]
        put(143,'§10.9.17',group,'普通话送气与非送气 · 第 '+str(j+1)+' 例',
            '原文比较重音级别。此处按例组保留，不能把不同程度的送气统一替换成同一个符号。','例组','')
    examples(143,'17',[2425,2429,2433],'普通话送气成员','各项前面的重音符号另见原页。')
    for j,q in enumerate([2737,2750,2762,2775,2788,2801,2814,2827,2840]):
        examples(144,'20',[q],'元音 '+str(j+1),'比较元音与相应的成音节喉音。原文只用于示范。')
        group=[(v,book.pages[144][v][0]) for v in (q+6,q+7)]
        assert group[1][1]==845
        put(144,'§10.9.20',group,'成音节喉音 '+str(j+1),'示范性转写，附标紧贴底字，保留两笔的位置。','附标叠印','')
    for a,b,tag in [(1058,1079,'A'),(1084,1105,'B'),(1265,1279,'C'),(1284,1299,'D')]:
        samples=[q for q,s,*_ in book.area(145,0,600,430,540) if a<=q<=b and s not in (206,249)]
        examples(145,'21',samples,'唇位比较 '+tag,'按正文组内次序定位。另可对照图 10.9.18。')
    examples(145,'22',[2267],'齿龈半单侧边音','与图 10.9.9 和图 10.9.11 交叉核对。')

    new=book.rows[start:]
    ids={int(s) for r in new for s in r[6].split()}
    print('Appendix',len(new),'parts',sum(len(r[6].split()) for r in new),'unique',len(ids),'trials',sum(bool(r[9]) for r in new))
    assert (len(new),len(ids),sum(len(r[6].split()) for r in new))==(891,479,989)
    assert set(WIDTHS)<=ids and all(r[12] for r in new)
    with (OUT/'appendix.tsv').open('w',encoding='utf-8-sig',newline='') as f:
        w=csv.writer(f,delimiter='\t',lineterminator='\n')
        w.writerow('reading_id reference page paint_seq shape_ids label shape_codes kind input_codes features note'.split())
        w.writerows(rows)

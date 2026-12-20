"""Cross-check each stop and stopstrictive against its own numbered orogram."""
import csv
from plan import OUT,u
from components import CONSONANT_FORMS
from stop_draw import SEMIS
from nasals import DIGITS as D

PLAIN='唇齿 齿 齿龈 硬腭 软腭 圆唇软腭'
GROOVED='齿 龈后 龈后硬腭 突唇龈后硬腭 前硬腭'
# Section, first list number, first drawing number, list page or page breaks,
# drawing page, series and places in list order. A number alone is ambiguous.
GROUPS=[
 ('10.3.1',1,1,101,102,'前部塞音',
  '双唇 圆唇双唇 腭化双唇 软腭化双唇 圆唇软腭化双唇 小舌化双唇 圆唇小舌化双唇 唇齿 圆唇唇齿 唇与舌尖 半齿龈化双唇 齿及双唇 半唇化齿 唇齿化齿（舌尖低） 唇齿化齿龈前部（舌尖高） 齿（舌尖低） 齿（舌尖高） 圆唇齿 软腭化齿 小舌化齿 齿与齿龈间 半唇化齿与齿龈间 齿龈及双唇 齿龈 半唇化齿龈 圆唇齿龈 软腭化齿龈 小舌化齿龈 圆唇软腭化齿龈 齿龈后部 舌尖龈后 龈后及双唇 圆唇舌尖龈后 软腭化舌尖龈后 圆唇软腭化舌尖龈后 龈后偏后 舌尖硬腭 圆唇舌尖硬腭 圆唇软腭化舌尖硬腭'),
 ('10.3.2',38,38,[(49,102),(62,103)],103,'后部塞音',
  '龈后硬腭 突唇龈后硬腭 龈后软腭 突唇龈后软腭 前硬腭 双唇化前硬腭 圆唇前硬腭 pro-palatal 硬腭 圆唇硬腭 小舌化硬腭 圆唇小舌化硬腭 后硬腭 前软腭 软腭 圆唇软腭 软腭及双唇 半齿化软腭 软腭及齿 软腭及齿龈 小舌 圆唇小舌 咽化小舌 圆唇咽化小舌 咽'),
 ('10.3.3',63,63,103,104,'喉塞音','喉 圆唇喉 腭化喉 小舌化喉'),
 ('10.3.4',67,67,104,104,'半塞音','双唇 齿 齿龈 舌尖龈后 硬腭 软腭 小舌 喉'),
 ('10.4.1',1,1,105,106,'塞擦音',
  '双唇 圆唇双唇 唇齿 齿（舌尖低） 齿（舌尖高） 圆唇齿 软腭化齿 圆唇软腭化齿 小舌化齿 圆唇小舌化齿 齿龈 圆唇齿龈 舌尖龈后 圆唇舌尖龈后 硬腭 圆唇硬腭 小舌化硬腭 后硬腭 前软腭 软腭 圆唇软腭 小舌 圆唇小舌 咽化小舌 圆唇咽化小舌'),
 ('10.4.2',26,26,[(46,106),(59,107),(64,108)],107,'沟形塞擦音',
  '唇齿化齿（舌尖低） 唇齿化齿（舌尖高） 小舌及唇齿化齿 齿 圆唇齿 齿与齿龈间 圆唇齿与齿龈间 齿龈 圆唇齿龈 突唇齿龈 软腭化齿龈 圆唇软腭化齿龈 舌尖龈后 圆唇舌尖龈后 软腭化舌尖龈后 圆唇舌尖龈后（见前后项） 舌尖硬腭 圆唇舌尖硬腭 龈后硬腭（舌尖低） 半突唇龈后硬腭 突唇龈后硬腭 过度圆唇龈后硬腭 龈后硬腭（舌尖高） 半突唇龈后硬腭（舌尖高） 突唇龈后硬腭（舌尖高） 过度圆唇龈后硬腭（舌尖高） 龈后前软腭 半突唇龈后前软腭 突唇龈后前软腭 过度圆唇龈后前软腭 龈后软腭 半突唇龈后软腭 突唇龈后软腭 过度圆唇龈后软腭 唇齿化龈后软腭 前硬腭 双唇化前硬腭 圆唇前硬腭 pro-palatal'),
 ('10.4.3',65,61,108,108,'边塞擦音','齿 齿龈 圆唇齿龈 软腭化齿龈 圆唇软腭化齿龈 龈后 龈后硬腭 前硬腭 硬腭 软腭 小舌'),
 ('10.4.4',76,72,108,108,'击颤类塞擦音','齿龈轻击 齿龈颤动 小舌颤动 圆唇小舌颤动'),
 ('10.4.5',80,76,[(81,108),(86,109)],109,'塞擦音（后段弱化）','双唇 唇齿 齿 硬腭 软腭 圆唇软腭 小舌'),
 ('10.4.6',87,83,109,109,'沟形塞擦音（后段弱化）','齿 齿龈 龈后 龈后硬腭 突唇龈后硬腭 前硬腭 硬腭 后硬腭'),
 ('10.4.7',95,91,109,110,'半塞擦音（首段缩短）',PLAIN),
 ('10.4.8',101,97,110,110,'沟形半塞擦音（首段缩短）',GROOVED),
 ('10.4.9',106,102,110,110,'半塞擦音（半塞起始）',PLAIN),
 ('10.4.10',113,108,111,111,'沟形半塞擦音（半塞起始）',GROOVED)]

def data(book,pg):
    a=[(q,s,x,y,e) for q,(s,x,y,e) in book.pages[pg].items()]
    for i,(q,s,x,y,e) in enumerate(a):
        if s not in D or i<1:continue
        if a[i-1][1] in D and abs(a[i-1][3]-y)<1.5 and abs(a[i-1][2]-x)<10:continue
        num=D[s]
        for z,t,j,k,*_ in a[i+1:i+3]:
            if t not in D or abs(k-y)>1.5 or abs(j-x)>15: break
            num+=D[t]
        if len(num)<2:continue
        n=int(num)
        if a[i-1][1] in [314,261] and x<170:
            start=i-1
            while a[start-1][1] in (314,261):start-=1
            j=next(j for j in range(start-1,start-18,-1) if a[j][1] in (309,260))
            block=[(q,t) for q,t,*_ in a[j+1:start] if t!=206]
            yield (pg,'L',n),block
        else:
            ext=36 if pg==104 and n in range(63,67) else 15
            sy=y-ext
            near=[(xx,q,t) for q,t,xx,yy,*_ in a if abs(x+4-xx)<32 and abs(sy-yy)<=6 and t not in (607,567,1622,315)]
            block=[(q,t) for xx,q,t in sorted(near) if t!=267]
            yield (pg,'F',n),block

def following(book,pg,last):
    # Read any additional square-bracket groups between the superscript
    # number and the place name. Retain single and double brackets separately.
    a=list(book.pages[pg].items())
    i=next(j for j,(q,g) in enumerate(a) if q==last)+1
    while a[i][1][0] in (314,261):i+=1
    assert a[i][1][0] in D
    while a[i][1][0] in D:i+=1
    while a[i][1][0]==309:
        start=i
        while a[i][1][0]==309:i+=1
        count=i-start
        assert count in (1,2)
        run=[]
        while a[i][1][0]!=314:
            q,(sid,x,y,e)=a[i]
            if sid!=206:run.append((q,sid))
            i+=1
        assert len(run) in (1,2) and all(r[0]==314 for q,r in a[i:i+count])
        i+=count
        yield count,run
        if a[i][1][0]==244:i+=1

# Numbered cross-references, restricted to the discrepant rows. These are
# observations, never rules for silently replacing the source symbols.
CHECKS={
 ('10.3.1',28):'图 10.1 的 3.6 列用正文另写 #2231、#2232。正文主符号也见于 3.5 列。图 28 与正文 29 同形。',
 ('10.3.1',29):'图 29 与正文 28 的另写同形，正文 29 与图 28 同形。请对照图 10.1 的 3.6 列。',
 ('10.3.2',55):'图 55 与正文 56 同形，正文 55 与图 57 同形。',
 ('10.3.2',56):'图 56 与正文 57 同形，正文 56 与图 55 同形。图 10.1 的 9.5 列也用正文 56 的符号。',
 ('10.3.2',57):'图 57 与正文 55 同形，正文 57 与图 56 同形。',
 ('10.4.1',6):'清音相同。图 10.1 的 2.4 列与正文同用 #2205 表示浊音。图中 #2410 另见正文 10。'}

def verify_stops(book):
    with (OUT/'contoids.tsv').open(encoding='utf-8-sig') as f:
        chart={(r['place_code'],r['row']):r['shape_ids'] for r in csv.DictReader(f,delimiter='\t')}
    for col,line,pair in [('3.6',3,'2231 2232'),('3.5',3,'1723 1724'),
                          ('9.5',3,'2283 2284'),('2.4',5,'2204 2205')]:
        assert ' '.join(chart[col,str(i)] for i in (line,line+1))==pair
    blocks={}
    for pg in range(101,112):
        for key,row in data(book,pg):
            assert key not in blocks and len(row) in (1,2),(key,row)
            blocks[key]=row
    def put(pg,ref,num,items,label,note,bases=None):
        for j,(q,sid) in enumerate(items):
            role=('清','浊')[j] if len(items)==2 else '单列'
            name=f'{num:02} · {label} · {role}'
            cp=book.p.rows[sid]['cp']
            if bases:
                base=bases[j][1]
                assert SEMIS[base]==sid
                book.add(pg,ref,q,sid,name,chr(book.p.rows[base]['cp']),'替代排印',
                         note+' 双点形也可直接输入 '+u(cp)+'。','ss03=1')
            elif sid in CONSONANT_FORMS:
                book.add(pg,ref,q,sid,name,CONSONANT_FORMS[sid],'组合排印',note+' 原形码 '+u(cp)+'。','ss02=1')
            elif cp in book.cm:
                book.add(pg,ref,q,sid,name,chr(cp),'原字形',note)
            else:
                assert book.p.rows[sid]['source']=='PDF'
                book.add(pg,ref,q,sid,name,'','仅校样',note)
    def ids(block,i=1):
        return ' '.join(str(pair[i]) for pair in block)
    results=[];diff=[];explained=[]
    for ref,a,b,pages,fp,series,places in GROUPS:
        for index,place in enumerate(places.split()):
            n=a+index
            if ref=='10.4.9' and n==111:n=112
            m=b+index
            pg=pages if isinstance(pages,int) else next(p for end,p in pages if n<=end)
            left=blocks.pop((pg,'L',n))
            right=blocks.pop((fp,'F',m))
            alt=[];simple=[]
            tail=list(following(book,pg,left[-1][0]))
            label=place+' · '+series
            note=f'正文 {n:02} ↔ 图 {m:02}。'
            if ref=='10.3.4':
                # Two equivalent spellings. The double brackets precede the dotted pair.
                alt=left
                left=[(max(q for q,(s,x,y,e) in book.pages[pg].items()
                           if s==sid and alt[0][0]-12<=q<alt[0][0]),sid) for _,sid in right]
                note+=' 正文另列纵向双点写法。'
            for count,run in tail:
                if count==2 or (pg==103 and run==[(1208,1752)]):
                    assert not alt
                    alt=run
                    note+=' 正文另列一种写法。'
                else:
                    assert not simple
                    simple=run
            if ref=='10.3.1' and n==28:
                assert ids(alt)=='2231 2232'
                note+=' 另写与图 29 同形。'
            if ref=='10.3.2' and 54<=n<=57:
                note+=' 图中从左到右为 54、57、55、56，按印出的编号保留。'
            if ref=='10.4.9' and n==112:note+=' 正文从 110 跳到 112。'
            assert len(left)==len(right)==(1 if ref=='10.3.3' or (ref=='10.3.4' and n==74) else 2)
            same=ids(left)==ids(right)
            match='主符号' if same else '另写' if ids(alt)==ids(right) else '简记' if ids(simple)==ids(right) else '待核'
            if not same:
                if match=='另写':
                    explained.append((ref,n))
                    note+=' 图与正文双括号内的另写相同。'
                elif match=='简记':
                    note+=' 图与正文单括号内的简记相同。'
                else:
                    note+=' 图文待核。'+CHECKS[ref,n]
                diff.append((ref,n,ids(left),ids(right)))
                note+=f' 图文异形，正文 #{ids(left)}，图 #{ids(right)}。'
            put(pg,'§'+ref,n,left,label,note)
            put(fp,ref,m,right,label,note)
            if alt:put(pg,'§'+ref,n,alt,label+(' · 纵向双点' if ref=='10.3.4' else ' · 另写'),note,left if ref=='10.3.4' else None)
            if simple:put(pg,'§'+ref,n,simple,label+' · 简记',note)
            available=all(book.p.rows[s]['cp'] in book.cm for _,s in left+right+alt+simple)
            results.append([ref,index+1,label,n,pg,ids(left,0),ids(left),m,fp,ids(right,0),ids(right),
                            int(same),ids(alt,0),ids(alt),ids(simple,0),ids(simple),match,int(available)])
    print('Stops and stopstrictives',len(results),'different',diff,'main',sum(r[-1] for r in results))
    assert diff==[
        ('10.3.1', 6, '1709 1710', '2331 2332'),
        ('10.3.1', 7, '2329 2330', '2333 2334'),
        ('10.3.1', 20, '883 1108', '2343 2344'),
        ('10.3.1', 28, '1723 1724', '2349 2350'),
        ('10.3.1', 29, '2349 2350', '2231 2232'),
        ('10.3.2', 55, '2367 2368', '2283 2284'),
        ('10.3.2', 56, '2283 2284', '2369 2370'),
        ('10.3.2', 57, '2369 2370', '2367 2368'),
        ('10.4.1', 6, '2204 2205', '2204 2410'),
        ('10.4.1', 9, '2201 2202', '2411 2412'),
        ('10.4.1', 10, '2409 2410', '2413 2414'),
        ('10.4.2', 28, '2419 2420', '2421 2422')]
    assert explained==[('10.3.1',6),('10.3.1',7),('10.3.1',20),
                       ('10.4.1',9),('10.4.1',10),('10.4.2',28)]
    assert sum(r[-2]=='待核' for r in results)==6
    assert sum(bool(r[12]) for r in results)==20 and sum(bool(r[14]) for r in results)==64
    assert not blocks and len(results)==192 and all(r[-1] for r in results),blocks
    new=[r for r in book.rows if 101<=r[2]<=111]
    assert len(new)==920 and all(r[12] for r in new)
    assert {int(r[6]) for r in new if r[10]=='ss03=1'}==set(SEMIS.values())
    with (OUT/'stops.tsv').open('w',encoding='utf-8-sig',newline='') as f:
        w=csv.writer(f,delimiter='\t',lineterminator='\n')
        w.writerow('section position label list_no list_page list_seq list_sid figure_no figure_page figure_seq figure_sid same_shape alternate_seq alternate_sid simple_seq simple_sid figure_matches all_in_NPT'.split())
        w.writerows(results)

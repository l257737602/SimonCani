"""Numbered lists and diagrams from MAIN pp.112–131. The numbers in the
book are local to each list and picture, often duplicated or discontinuous.
"""
import csv
from plan import OUT,u
from components import CONSONANT_FORMS

# (section, list labels, plate labels, manner, places). Never renumber a plate.
def seq(a,b):
    return [str(i).zfill(2) for i in range(a,b+1)]
def paired(a,b):
    return [f'{j}–{j+1}' for j in range(a,b,2)]
DORSAL=' '.join(place+form for place in
    '硬腭 圆唇硬腭 后硬腭 圆唇后硬腭 前软腭 圆唇前软腭 provelar 圆唇provelar 软腭 圆唇软腭 小舌化圆唇软腭'.split()
    for form in ('','·动态','·半近音','·动态半近音'))
SERIES=[
 ('10.5.1',seq(1,40),None,'擦音',
  '双唇 圆唇双唇 腭化双唇 软腭化双唇 小舌化双唇 唇与舌尖 唇齿 圆唇唇齿 腭化唇齿 软腭化唇齿 圆唇软腭化唇齿 小舌化唇齿 圆唇小舌化唇齿 齿或前齿（舌尖低） 齿间（舌尖前伸） 齿（舌尖高） 圆唇齿 腭化齿 软腭化齿 小舌化齿 齿龈 圆唇齿龈 舌尖龈后 圆唇舌尖龈后 硬腭 圆唇硬腭 小舌化硬腭 后硬腭 前软腭 软腭 圆唇软腭 前小舌 圆唇前小舌 小舌 圆唇小舌 咽化小舌 圆唇咽化小舌 前咽 咽 圆唇咽'),
 ('10.5.2',paired(41,52),None,'喉擦音及半擦音','喉擦音 圆唇喉擦音 腭化喉擦音 喉半擦音 圆唇喉半擦音 腭化喉半擦音'),
 ('10.5.3',seq(53,97),None,'沟形擦音',
  '前伸齿 齿（舌尖低） 圆唇齿 唇齿化齿 齿与齿龈间 圆唇齿与齿龈间 唇齿化齿与齿龈间 小舌化齿或齿龈前部 唇齿及小舌化齿 齿龈 圆唇齿龈 突唇齿龈 软腭化齿龈 小舌化齿龈 齿龈后部 圆唇齿龈后部 舌尖龈后 圆唇舌尖龈后 软腭化龈后 圆唇软腭化龈后 小舌化龈后 圆唇小舌化龈后 龈后偏后 舌尖硬腭 圆唇舌尖硬腭 龈后硬腭（舌尖低） 半突唇龈后硬腭（舌尖低） 突唇龈后硬腭（舌尖低） 过度圆唇龈后硬腭（舌尖低） 龈后硬腭（舌尖高） 半突唇龈后硬腭（舌尖高） 突唇龈后硬腭（舌尖高） 过度圆唇龈后硬腭（舌尖高） 龈后前软腭 半突唇龈后前软腭 突唇龈后前软腭 过度圆唇龈后前软腭 龈后软腭 半突唇龈后软腭 突唇龈后软腭 过度圆唇龈后软腭 前硬腭 双唇化前硬腭 圆唇前硬腭 pro-palatal'),
 ('10.5.4',seq(98,117),seq(93,112),'半擦音',
  '双唇 唇齿 唇化唇齿 腭化唇齿 齿 齿龈 龈后 硬腭 边化硬腭 后硬腭 圆唇硬腭 圆唇后硬腭 前软腭 软腭 圆唇软腭 前小舌 小舌 前咽 咽 圆唇咽'),
 ('10.5.5',seq(118,131),seq(112,125),'沟形半擦音',
  '前伸齿 齿 齿与齿龈间 齿龈 齿龈后部 龈后 小舌化龈后 龈后偏后 舌尖硬腭 龈后硬腭 突唇龈后硬腭 前硬腭 硬腭 后硬腭'),
 ('10.6.1',seq(1,30),None,'前部近音',
  '双唇 双唇·半近音 圆唇双唇 腭化双唇 软腭化双唇 小舌化双唇 唇齿 唇齿·半近音 圆唇唇齿 圆唇唇齿·半近音 腭化唇齿 小舌化唇齿 小舌化唇齿·半近音 齿 齿·半近音 齿与齿龈间 齿与齿龈间·半近音 齿龈 齿龈半沟形 齿龈半沟形·半近音 齿龈后部半沟形 齿龈后部半沟形·半近音 舌尖龈后 舌尖龈后·半近音 圆唇舌尖龈后 舌尖硬腭 圆唇舌尖硬腭 前硬腭 圆唇前硬腭 小舌化硬腭·动态'),
 ('10.6.2',seq(31,74),None,'舌面近音',DORSAL),
 ('10.6.3',seq(75,82),None,'后部近音','前小舌 小舌 圆唇小舌 咽化小舌 圆唇咽化小舌 前咽 咽 圆唇咽'),
 ('10.6.4',seq(83,86),None,'鼻化近音','硬腭·动态 硬腭·动态半近音 圆唇软腭·动态 圆唇软腭·动态半近音'),
 ('10.6.5.1',seq(87,96),None,'弱化喉近音','喉 喉·半近音 圆唇喉 圆唇喉·半近音 腭化喉 腭化喉·半近音 软腭化喉 软腭化喉·半近音 圆唇软腭化喉 圆唇软腭化喉·半近音'),
 ('10.6.5.2',['']*5,None,'中间发声的喉近音','喉 圆唇喉 腭化喉 软腭化喉 圆唇软腭化喉'),
 ('10.6.6',seq(96,104),None,'舌尖舌叶边化近音','略圆唇唇齿化龈后 齿 齿龈 软腭化齿龈 小舌化齿龈 舌尖龈后 略圆唇龈后 软腭化龈后 略圆唇软腭化龈后'),
 ('10.6.7',seq(105,109),None,'舌面边化近音','略圆唇龈后化前软腭 略圆唇龈后化前软腭·半近音 略圆唇小舌龈后化软腭 略圆唇小舌龈后化软腭·半近音 provelar·半近音'),
 ('10.7.1',seq(1,11),None,'颤音','双唇 齿 齿龈 圆唇齿龈 软腭化齿龈 小舌化齿龈 龈后 舌尖硬腭 前硬腭 小舌 圆唇小舌'),
 ('10.7.2',seq(12,22),seq(12,20)+['20','22'],'轻击音','双唇 唇齿 齿 齿龈 圆唇齿龈 软腭化齿龈 小舌化齿龈 龈后 舌尖硬腭 前硬腭 小舌'),
 ('10.7.3',seq(23,28),seq(22,27),'闪音','唇齿 齿龈 软腭化齿龈 小舌化齿龈 龈后 舌尖硬腭'),
 ('10.7.4',['29','30']+seq(30,34),seq(29,35),'擦颤音','齿龈 前软腭 软腭 小舌 圆唇小舌 咽化小舌 咽'),
 ('10.7.5',seq(35,37),None,'擦轻击音','齿龈 软腭 小舌'),
 ('10.7.6',seq(38,40),None,'边化轻击音及闪音','齿龈轻击 齿龈闪音 软腭化齿龈闪音'),
 ('10.8.1',seq(1,30),None,'边音',
  '唇与舌尖 齿 圆唇齿 软腭化齿 小舌化齿 齿与齿龈间 齿龈 圆唇齿龈 软腭化齿龈 圆唇软腭化齿龈 半软腭化齿龈 圆唇半软腭化齿龈 小舌化齿龈 圆唇小舌化齿龈 龈后 圆唇龈后 软腭化龈后 舌尖硬腭 圆唇舌尖硬腭 龈后硬腭 前硬腭 pro-palatal 硬腭 后硬腭 前软腭 软腭 圆唇软腭 软腭及齿龈 前小舌 小舌'),
 ('10.8.2',seq(31,40),None,'单侧边音','齿 齿龈 前软腭化齿龈 圆唇前软腭化齿龈 软腭化齿龈 小舌化齿龈 龈后硬腭 前硬腭 硬腭 后硬腭'),
 ('10.8.3',seq(41,51),None,'边擦音','齿 齿龈 圆唇齿龈 软腭化齿龈 圆唇软腭化齿龈 龈后 龈后硬腭 前硬腭 硬腭 软腭 小舌'),
 ('10.8.4',seq(52,54),None,'轻击边音','齿龈 龈后 舌尖硬腭'),
 ('10.8.5',seq(55,69),None,'半边音',
  '齿龈 软腭化齿龈 半软腭化齿龈 圆唇软腭化齿龈 圆唇半软腭化齿龈 小舌化齿龈 圆唇小舌化齿龈 龈后 前硬腭 硬腭 前软腭 软腭 圆唇软腭 小舌 圆唇小舌'),
 ('10.8.6',[''],['70'],'diaphone','齿龈边化轻击与轻击边音')]

from nasals import DIGITS as D
def numbers(a):
    for i,(q,s,x,y,e) in enumerate(a):
        if s not in D:continue
        if i and a[i-1][1] in D and abs(a[i-1][3]-y)<1.5 and abs(a[i-1][2]-x)<10:continue
        num=D[s]
        for z,t,j,k,_ in a[i+1:i+3]:
            if t not in D or abs(k-y)>1.5 or abs(j-x)>15:break
            num+=D[t]
        if len(num)>=2:yield i,num,x,y

def table(book):
    left=[];right=[]
    for pg in range(112,132):
        a=[(q,*row) for q,row in book.pages[pg].items()]
        diagrams=[]
        for i,num,x,y in numbers(a):
            n=int(num)
            if (pg==113 and y<150 and n%2==0) or (pg==114 and y>730) or (pg==116 and x>220 and y>283 and n==101): continue
            if x<170 and a[i-1][1] in (314,261,149):
                j=i-1-int(a[i-1][1]==149)
                while a[j-1][1] in (314,261):j-=1
                k=next(k for k in range(j-1,j-22,-1) if a[k][1] in (309,260))
                main=[(q,s) for q,s,*_ in a[k+1:j] if s not in (206,147,149,267)]
                start=i+len(num)
                if pg==113 and y<150:
                    assert a[start][1]==166 and D[a[start+1][1]]+D[a[start+2][1]]==str(n+1)
                    num+='–'+str(n+1);start+=3
                side=[]
                while a[start][1] in (309,147):
                    bracket=a[start][1]==147
                    if bracket:
                        start+=1
                        if a[start][1]!=309:
                            if [s for q,s,*_ in a[start:start+3]]!=[137,124,309]:break
                            start+=2
                    dup=a[start+1][1]==309
                    start+=1+dup
                    end=next(k for k in range(start,start+12) if a[k][1]==314)
                    group=[(q,s) for q,s,*_ in a[start:end] if s not in (206,147,149,267)]
                    side.append(('另写' if dup or bracket else '简记',group))
                    start=end+1+dup+bracket
                left.append((pg,num,main,side))
            else:
                shift=15
                if pg==122 and n>=87:
                    qq={87:(1576,1577),88:(1583,1584),89:(1772,1774),90:(1777,1779),
                        91:(1801,1803),92:(1806,1808),93:(1786,1788),94:(1791,1793),
                        95:(1816,1818),96:(1821,1823)}[n]
                    run=[(q,book.pages[pg][q][0]) for q in qq]
                else:
                    near=sorted((xx,q,s) for q,s,xx,yy,e in a if abs(x+4-xx)<31 and abs(y-shift-yy)<10 and s not in (607,567,1622,315,267,147,149,827))
                    run=[(q,s) for xx,q,s in near]
                diagrams.append((y,x,num,run))
        diagrams.sort(key=lambda z:-z[0])
        while diagrams:
            top=diagrams[0][0]
            group=[r for r in diagrams if r[0]>top-10]
            diagrams=diagrams[len(group):]
            for y,x,num,run in sorted(group,key=lambda z:z[1]):
                right.append((pg,num,run))
    # §10.8.6 gives its diaphone in a sentence, with number 70 only on the plate.
    left.append((131,'',[(281,599)],[]))
    # Six list pairs each take two independent larynx illustrations.
    assert [(pg,n) for pg,n,g in right[40:52]]==[(114,n) for n in seq(41,52)]
    right=right[:40]+[(114,right[j][1]+'–'+right[j+1][1],right[j][2]+right[j+1][2])
                      for j in range(40,52,2)]+right[52:]
    # One shared illustration without a printed symbol for the five phones.
    unnumbered=[(123,'',[(q,s)],[])for q,s in zip((352,404,465,530,593),(716,723,720,721,722),strict=True)]
    left=left[:221]+unnumbered+left[221:]
    right=right[:221]+[(123,'',[]) for _ in unnumbered]+right[221:]
    assert len(left)==len(right)==351
    return left,right

NOTES={
 ('10.5.1','12'):'图 12 的清浊两形另见正文 13，两形下方各有一道弧。',
 ('10.5.1','40'):'浊音字形需核对，图中 #1835 另见正文 43–44。',
 ('10.5.2','45–46'):'图 45、46 的符号均印为 #2504。正文第二项为 #2505，图中的喉部状态不同。',
 ('10.5.4','99'):'按图中第 2 项配对。清音 #2573 的下伸笔画比正文 #2550 多 113 个字体单位。浊音的两个轮廓很接近。',
 ('10.6.1','13'):'两处的上部或横笔有别，保留两形。',
 ('10.6.4','84'):'正文 #1678 带鼻化记号，图中 #672 未带同一记号。图 83 和 84 的软腭与声道线可供对读。',
 ('10.6.5.1','93'):'清音 #2666、#2670 同宽，差别集中在字脚曲线和个别轮廓点，可能是制版差异。',
 ('10.6.5.1','95'):'清音 #2675、#2671 同宽，差别集中在字脚曲线和个别轮廓点，可能是制版差异。',
 ('10.6.7','106'):'图 106 和正文 107 同形。图中的实线和虚线也需对读。',
 ('10.6.7','107'):'图 107 和正文 106 同形。保留图 106、107 的实际排列。',
 ('10.7.3','28'):'正文另有括号内的清音，图 27 只列浊音，斜杠占位。'}
def plate_id(ref,n):
    if ref=='10.6.5.1' and int(n)>=89:return '10.6.5.2'
    return {'10.6.6':'10.6.6.2','10.6.7':'10.6.6.3','10.6.5.2':'10.6.5.2 旁图'}.get(ref,ref)
def ids(group,k=1):
    return ' '.join(str(item[k]) for item in group)
def classification(n,group,other,side):
    if not other:return '共用图'
    if ids(group)==ids(other):return '主符号'
    for role,g in side:
        if ids(g)==ids(other):return role
    return '待核'

def details(book):
    left,right=table(book)
    groups=[(ref,j,n,m,place+' · '+manner) for ref,nos,figs,manner,places in SERIES
            for j,(n,m,place) in enumerate(zip(nos,figs or nos,places.split(),strict=True),1)]
    for (ref,j,n,m,label),(pg,num,g,side),(fp,fig,other) in zip(groups,left,right,strict=True):
        assert n==num and m==fig,(ref,j,n,m,num,fig)
        assert len(g) in (1,2) and len(other)<=2
        state=classification(n,g,other,side)
        text=f'正文 {n or "无编号"} ↔ 图 {m or "未编号"}。'
        if ref=='10.5.4':text+=' 标题列 18 项，实际 20 行，配图从 93 编起。'
        if ref=='10.5.5':text+=' 配图从 112 另起，与上一组末项重号。'
        if ref=='10.6.2':text+=' 标题列 43 项，正文与配图各有 44 项。'
        if (ref,j)==('10.6.2',43):text+=' 正文 73 印有 dynamic 一词。对照 74 和图中箭头，保留两项。'
        if ref in ('10.6.5.1','10.6.6') and n=='96':text+=' 96 在两个小节中重用。'
        if ref=='10.6.5.2':text+=' 五个无编号符号共用右侧一幅喉部图，图内不另印符号。'
        if ref=='10.7.2' and m=='20':text+=' 图 20 印了两次，按图中位置配对。'
        if ref=='10.7.4':text+=' 正文连续印两次 30，配图由 29 到 35。'
        if ref=='10.8.6':text+=' 正文在段落内给出符号，只有图中标 70。'
        if state=='待核':text+=' 详表待核。'+NOTES[ref,n]
        if state in ('另写','简记'):text+=' 图中采用正文'+state+'。'
        yield (ref,j,label,n,pg,g,plate_id(ref,n),m,fp,other,side,state,text)

def verify_details(book):
    def put(pg,where,num,block,title,note,mode=''):
        for i,(q,s) in enumerate(block):
            label=(num or '无编号')+' · '+title
            if mode:label+=' · '+mode
            if len(block)==2:label+=' · '+('清音位','浊音位')[i]
            if len(block)==4:label+=' · '+('清音','清音附加字母','浊音','浊音附加字母')[i]
            cp=book.p.rows[s]['cp']
            if s in CONSONANT_FORMS:
                book.add(pg,where,q,s,label,CONSONANT_FORMS[s],'组合排印',note+' 可直接输入 '+u(cp)+'。','ss02=1')
            elif cp in book.cm:
                book.add(pg,where,q,s,label,chr(cp),'原字形',note)
            else:
                assert book.p.rows[s]['source']=='PDF'
                book.add(pg,where,q,s,label,'','仅校样',note)
    start=len(book.rows)
    rows=[]
    for ref,j,title,n,pg,g,plate,m,fp,other,side,state,text in details(book):
        put(pg,'§'+ref,n,g,title,text)
        put(fp,plate,m,other,title,text)
        for role,additional in side:
            put(pg,'§'+ref,n,additional,title,text,role)
        complete=all(book.p.rows[s]['cp'] in book.cm for _,s in g+other+[z for _,h in side for z in h])
        rows.append([ref,j,title,n,pg,ids(g,0),ids(g),plate,m,fp,ids(other,0),ids(other),
                    ' | '.join(k for k,h in side),' | '.join(ids(h,0) for k,h in side),
                    ' | '.join(ids(h) for k,h in side),state,int(complete),text])
    # Four tongue cross-sections contrast lateral, semi-lateral, lateralized and ordinary.
    for q,s,title in [(2139,287,'边近音'),(2121,2126,'半边音'),(2158,668,'边化近音'),(2107,654,'普通近音')]:
        put(123,'10.6.6.1','',[(q,s)],title,'依次比较舌两侧的空间与接触，不能把边化和半边音合并。')
    new=book.rows[start:]
    from collections import Counter
    states=Counter(r[-3] for r in rows)
    print('Series 10.5–8',len(rows),states,'occurrences',len(new),'in main',sum(r[12] for r in new))
    assert states=={'主符号':327,'另写':6,'简记':2,'共用图':5,'待核':11}
    assert len(new)==1365 and len({r[6] for r in new})==604
    assert all(r[12] for r in new) and all(r[-2] for r in rows)
    assert {(r[0],r[3]) for r in rows if r[-3]=='待核'}==set(NOTES)
    with (OUT/'details.tsv').open('w',encoding='utf-8-sig',newline='') as f:
        w=csv.writer(f,delimiter='\t',lineterminator='\n')
        w.writerow('section position label list_no list_page list_seq list_sid figure figure_no figure_page figure_seq figure_sid extra_role extra_seq extra_sid figure_matches all_in_NPT note'.split())
        w.writerows(rows)

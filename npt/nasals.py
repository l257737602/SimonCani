"""Pair the nasal lists and orograms by position WITHIN each series."""
import csv
from collections import defaultdict
from components import CONSONANT_FORMS
from plan import OUT,u

# The book reuses these superscript numerals as small plate numbers.
DIGITS={s:str(i) for i,s in enumerate([2302,704,701,1454,2175,2176,2182,2183,2309,2310])}
LABELS=[
 '双唇 圆唇双唇 齿龈化双唇 腭化双唇 前软腭化双唇 软腭化双唇 小舌化双唇 唇与舌尖 唇齿化双唇 唇齿 加强唇齿 圆唇唇齿 腭化唇齿 软腭化唇齿 小舌化唇齿 前齿 齿及双唇 双唇化齿 双唇及腭化齿 齿 圆唇齿 小舌化齿 齿与齿龈间 齿龈及双唇 双唇化齿龈 双唇及腭化齿龈 齿龈 圆唇齿龈 唇齿化齿龈 软腭化齿龈 半软腭化齿龈 小舌化齿龈 舌尖龈后 圆唇舌尖龈后 双唇化舌尖龈后 龈后及双唇 唇齿化龈后 舌尖硬腭 圆唇舌尖硬腭',
 '龈后硬腭 软腭化龈后硬腭 前硬腭 唇齿化前硬腭 pro-palatal 硬腭 圆唇硬腭 小舌化硬腭 后硬腭 前软腭 provelar 圆唇provelar 软腭 圆唇软腭 软腭及双唇 唇齿化软腭 软腭及齿 齿化软腭 软腭及齿龈 齿龈化软腭 小舌 圆唇小舌 咽化小舌 圆唇咽化小舌',
 '双唇 圆唇双唇 腭化双唇 软腭化双唇 唇与舌尖 唇齿 圆唇唇齿 腭化唇齿 软腭化唇齿 齿及双唇 前齿 齿及双唇 圆唇齿及双唇 唇齿化齿 软腭化齿 齿与齿龈间 齿龈 圆唇齿龈 唇齿化齿龈 软腭化齿龈 小舌化齿龈 龈后 软腭化龈后 舌尖硬腭 圆唇舌尖硬腭 龈后硬腭 软腭化龈后硬腭 前硬腭 唇齿化前硬腭 硬腭 圆唇硬腭 小舌化硬腭 舌尖硬腭 前软腭 provelar 圆唇provelar 软腭 圆唇软腭 软腭及双唇 唇齿化软腭 软腭及齿龈 小舌 圆唇小舌 咽化小舌 圆唇咽化小舌']
# No global sequence. The second set actually has 24 labels on each side.
SERIES=[(1,1,39,97,716),(40,39,24,98,516),(61,61,45,99,578)]
def lists(book):
    out=defaultdict(list)
    for pg in range(96,101):
        a=list(book.pages[pg].items())
        for i,(q,(s,x,y,e)) in enumerate(a[:-3]):
            if s!=314 or x>=142 or a[i+1][1][0] not in DIGITS:continue
            number=int(''.join(DIGITS[r[0]] for _,r in a[i+1:i+4] if r[0] in DIGITS))
            end=i-1-int(a[i-1][1][0]==314)
            start=next(j for j in range(end-1,end-14,-1) if a[j][1][0]==309)
            middle=[r[0] for _,r in a[start+1:end]]
            opt=None
            if middle!=[267,206] and middle:
                assert middle==[147,middle[1],149,206]
                opt=a[start+2][0]
            group=1 if pg==96 else 2 if pg==97 or (pg==98 and y>550) else 3
            out[group].append((number,pg,a[end][0],opt))
    return out

def plate(book,pg,top,count):
    # Digits are separated from the actual symbols and are often painted last.
    events=book.pages[pg]
    for i in range(count):
        x=(88 if pg==98 else 77)+116*(i%4)
        y=top-44.7*(i//4)
        digits=sorted((x1,s,y1) for s,x1,y1,e in events.values()
                      if s in DIGITS and abs(x1-x)<23 and abs(y1-y)<7)
        assert len(digits) in (2,3),(pg,i,digits)
        n=int(''.join(DIGITS[s] for x1,s,y1 in digits))
        base=digits[0][2]-17
        run=sorted((x1,q,s) for q,(s,x1,y1,e) in events.items()
                   if abs(x1-x)<32 and abs(y1-base)<4 and s not in (147,149))
        ids=[s for x1,q,s in run]
        assert len(run) in (2,3) and ids[-2] in (267,827),(pg,i,n,run)
        yield n,pg,run[-1][1],run[0][1] if len(run)==3 else None

def verify_nasals(book):
    data=lists(book)
    def entry(ref,pg,q,label,note):
        sid=book.pages[pg][q][0];cp=book.p.rows[sid]['cp']
        if sid in CONSONANT_FORMS:
            book.add(pg,ref,q,sid,label,CONSONANT_FORMS[sid],'附标组合',note+' 对形码 '+u(cp)+'。','ss02=1')
        elif cp in book.cm:
            book.add(pg,ref,q,sid,label,chr(cp),'原形码',note)
        else:
            assert book.p.rows[sid]['source']=='PDF'
            book.add(pg,ref,q,sid,label,'','仅校样',note)
    results=[];diff=[]
    for group,(a,b,count,pg,top) in enumerate(SERIES,1):
        rows=data[group]
        pairs=plate(book,pg,top,count)
        for index,(label,row,fig) in enumerate(zip(LABELS[group-1].split(),rows,pairs,strict=True)):
            n,p,q,opt=row
            m,p2,q2,opt2=fig
            assert n==index+a and m==index+b,(group,n,m,index)
            left=book.pages[p][q][0];right=book.pages[p2][q2][0]
            ref='10.2.'+str(group)
            title=label+('半鼻音' if group==3 else '鼻音')
            note=f'正文 {n:02} ↔ 图 {m:02}。'
            if group==2:note+=' 标题列 23 项，实际按组内顺序配对 24 项。'
            if left!=right:
                diff.append((group,n,left,right))
                note+=f' 两处印形不同，正文 #{left}，图 #{right}。'
            entry('§'+ref,p,q,f'{n:02} · '+title,note)
            entry(ref,p2,q2,f'{m:02} · '+title,note)
            if opt is not None:
                entry('§'+ref,p,opt,f'{n:02} · '+title+' · 圆括号清音',note)
            if opt2 is not None:
                variant=group==3 and m in (82,83)
                entry(ref,p2,opt2,f'{m:02} · '+title+(' · 另一写法' if variant else ' · 清音'),note)
                if variant:
                    alt=114 if m==82 else 191
                    assert book.pages[p][alt][0]==book.pages[p2][opt2][0]
                    entry('§'+ref,p,alt,f'{n:02} · '+title+' · 另一写法',note)
            results.append([ref,index+1,title,n,p,q,left,m,p2,q2,right,int(left==right),
                opt if opt is not None else '',opt2 if opt2 is not None else ''])
    print('Nasal pairs',len(results),'different',diff)
    assert len(results)==108
    assert diff==[(1,5,2306,2275),(1,7,1641,2308),(1,15,1648,2313),(2,47,1665,2263),
                  (3,62,2156,2154),(3,87,2214,2326),(3,93,2212,2272)]
    with (OUT/'nasals.tsv').open('w',encoding='utf-8-sig',newline='') as fp:
        w=csv.writer(fp,delimiter='\t',lineterminator='\n')
        w.writerow('section position label list_no list_page list_seq list_sid figure_no figure_page figure_seq figure_sid same_shape list_unvoiced_seq figure_secondary_seq'.split())
        w.writerows(results)

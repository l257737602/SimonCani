"""Chapter 14, including the original paraphonic brackets and voice charts."""
from collections import Counter
from pathlib import Path
import re

CAPTIONS=(2624,2626,2628,2632,2643,2645,2654,2657,2661,2664,2666)
PLATES={i:[i+1] for i in (*CAPTIONS,2672)}
ORNAMENT_MARKS={'MAIN_227_1502'}
ORDER=[n for n in range(2602,2674) if n-1 not in PLATES]
NOTES=(2604,2609,2615,2620,2639,2647,2651,2656,2660,2668,2669,2671)
TOPICS=dict(zip((f'14.{i}' for i in range(9)),(
    '角色和任务','胸声、头声、假声和嘎裂声','什么是副语音','音高和音域','构音舌位',
    '语速、节奏、力度和构音姿态','发声的音质','喉室和音区','个人嗓音的分类'),strict=True))
COUNTS={2609:1,2615:1,2620:1,2621:1,2622:1,2623:2,2636:2,2637:2,2638:2,2639:4,
        2640:3,2641:4,2642:2,2643:3,2647:2,2648:3,2649:1,2651:5,2652:4,2656:1,
        2657:1,2670:4,2672:1}
assert len(ORDER)==60 and sum(COUNTS.values())==51


def ranges(i,text):
    # Both sizes of angle brackets are in use. The French transcription in
    # §14.5 includes a square-bracketed sequence inside the paraphonic scope.
    for m in re.finditer(r'\U000f018d.*?\U000f0191|\U000f0193.*?\U000f0194|\[[^\[\]]*\]',text):
        yield m.span()


CHARTS={'M2664':('14.9.B',1,33),'M2666':('14.9.C',34,65)}
VOICES=Path(__file__).with_name('zh-14-voices.tsv')


def names(key,rows):
    chart,first,last=CHARTS[key]
    data=[v for v in rows(VOICES) if v['图号']==chart]
    assert [int(v['编号']) for v in data]==list(range(first,last+1))
    return data


def voice_boxes(items,work,rows):
    """Map the original PDF coordinates to the two unmodified printed plates."""
    from contextlib import closing
    import sqlite3
    from main_tail import PLATES as crops

    captions={x.key:x for x in items if x.key in CHARTS}
    figures={r['bookmark']:r for r in rows(work/'NPT-Main.tsv') if r['role']=='plate'}
    # Glyph IDs of the ten superscript digits in the diagrams.
    digits=(2302,704,701,1454,2175,2176,2182,2183,2309,2310)
    signs={730:'假声',733:'粗声',3096:'明亮',975:'鼻音'}
    results={}
    with closing(sqlite3.connect((work/'pages.sqlite').resolve().as_uri()+'?mode=ro',uri=True)) as db:
        for key,item in captions.items():
            mark=item.images[0][0]
            row=figures[mark]
            pg,start,end=(int(row[k]) for k in ('pdf_page','first_seq','last_seq'))
            stop,(left,bottom,right,top),number=crops[pg,start]
            assert end==stop and number==CHARTS[key][0]
            # The name list has a different reading order from the drawing codes.
            labels={}
            text=row['text'].replace('\U000f015b','ç').replace(' (also with )','')
            for part in text.split('|'):
                m=re.fullmatch(r'(\d+)\s+(.+)',part.strip())
                if m:
                    labels[m[1]]=m[2]
            evidence={seq:(sid,x,y) for seq,sid,x,y in db.execute(
                'SELECT seq,sid,x,y FROM evidence WHERE doc=1 AND page=? AND seq BETWEEN ? AND ?',
                (pg,start,end))}
            records=names(key,rows)
            assert labels=={v['编号']:v['英文'] for v in records}
            for v in records:
                n=v['编号']
                seq=int(v['原页序号'])
                assert [digits[int(c)] for c in n]==[evidence[seq+j][0] for j in range(len(n))]
                x,y=float(v['中心横坐标']),float(v['中心纵坐标'])
                _,gx,gy=evidence[seq]
                assert (gx+2.05*len(n)-x)**2+(gy+2-y)**2<225,n
                inside=[signs[s] for s,a,b in evidence.values() if s in signs and
                        abs(a+3-x)<3 and abs(b+4-y)<4]
                assert inside==([v['附标']] if v['附标'] else []),n
                r=7 if v['形状']=='菱' else 6
                assert left<x-r<x+r<right and bottom<y-r<y+r<top
                v['box']=','.join(f'{ratio*100:.3f}' for ratio in (
                    (x-r-left)/(right-left),(top-y-r)/(top-bottom),2*r/(right-left),2*r/(top-bottom)))
            results[key]=records
    assert Counter(v['附标'] for block in results.values() for v in block)=={
        '明亮':21,'粗声':1,'假声':1,'鼻音':3,'':39}
    return results

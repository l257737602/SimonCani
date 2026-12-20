"""Separate typographic forms and a scope audit for MAIN pp. 91–145."""
import csv
from collections import Counter
from plan import OUT, u
from sign_draw import WIDTHS

SIGNS={
    2083:('标题的 fl 连字','在 flaps 中。建议正文用字母 fl，项目码仅供对形。'),
    2152:('向右尖号','本章开头说明和总表所用的指示符。不要据复制值当作 @。'),
    2311:('小号上置 v 形','例项中位于底字右上方。保留原排印位置，需与上下文一起读。'),
    2353:('下置方框形附标','在组合中位于底字下方。项目码保留符号本身，仍须核对相对位移。'),
    2356:('上置横线','对照底字和原页位置。项目码只复现横线本身。'),
    2405:('K 与边音符号的合写','§10.4 和分项标题的类别符号，注意 K 与右侧部件相连。'),
    2406:('K 与颤音符号的合写','§10.4 和分项标题的类别符号，右侧竖笔低于基线。'),
    2456:('上置 s 形','见配套转写。属于小号上标系列。'),
    2457:('上置 z 形','见配套转写。属于小号上标系列。'),
    2486:('双横 H 形','擦音部分的标题和说明。另见上标形 #2503。'),
    2503:('上置双横 H 形','与 #2486 的字宽、字高和基线位置不同。'),
    2593:('上带波形的 J 形','近音部分的类别记号。波形已包括在该印形内。'),
    2595:('上置带弯钩竖笔','近音部分的类别记号，另核对其相邻符号。'),
    2685:('斜体 Fl 连字','Flaps 的首两字母。正文建议输入 Fl 并使用斜体，项目码仅供对形。'),
    2686:('上置减号和加号','两个符号在这里共用一个字形。不得按提取字符直接替换。')
}

def verify_signs(book):
    assert SIGNS.keys()==WIDTHS.keys()
    counter=Counter()
    for pg in range(91,146):
        for q,(sid,x,y,em) in book.pages[pg].items():
            if sid not in SIGNS:
                continue
            label,note=SIGNS[sid]
            book.add(pg,'第10章 · 字样',q,sid,label,chr(book.p.rows[sid]['cp']),'排印对形',note)
            counter[sid]+=1
    assert counter.keys()==SIGNS.keys() and sum(counter.values())==106

    # Include rotated headings and out-of-scope ink in the denominator.
    seen=Counter()
    for doc,pg,q,sid,reading,part in book.parts:
        if doc==1 and 91<=pg<=145:
            seen[sid]+=1
    first={}
    count=Counter()
    for pg,q,sid,subset,obj,code in book.db.execute(
            'select page,seq,sid,subset,obj,code from evidence where doc=1 and page between 91 and 145 order by page,seq'):
        first.setdefault(sid,[pg,q,subset,obj,f'0x{code:02X}'])
        count[sid]+=1
    with (OUT/'chapter10.tsv').open('w',encoding='utf-8-sig',newline='') as f:
        writer=csv.writer(f,delimiter='\t',lineterminator='\n')
        writer.writerow('shape_id status source display_code in_main paints recorded_paints first_page first_seq first_subset first_obj first_byte'.split())
        for sid in sorted(first):
            r=book.p.rows[sid]
            cp=r['cp']
            assert (cp is None and r['status']=='outside') or (cp in book.cm and r['source']!='PDF'),r
            writer.writerow([sid,r['status'],r['source'],u(cp),int(cp in book.cm),count[sid],seen[sid],*first[sid]])
    present=sum(book.p.rows[s]['cp'] in book.cm for s in first)
    assert (present,len(first))==(1552,1658)
    print('Chapter 10 audit',len(first),'unique shapes,',present,'assigned,',len(seen),'in occurrence ledger')

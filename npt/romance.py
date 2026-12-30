"""§7.32. Group the two original lists independently, using page geometry.

Spaces, font switches and paint order can change inside a variant. Preserve
both painted sequences and coordinates. Never deduce an inverse mapping.
"""
from collections import Counter,defaultdict
from itertools import chain
from catalog import packed,tsv
from plan import u
from scope_parts import TABLE

# Page: vertical limits, column boundaries, number of lines per column,
# number of bracketed entries, total non-blank paints.
PLATES={
    23:(110,489,(80,214,355,540),(27,27,26),80,542),
    24:(73,610,(78,223,389,540),(34,36,37),101,926),
}
CARRY={1723,1827,1858,1973,2006,2127}


def read_plate(db,p,pg):
    low,high,cuts,counts,n_entries,n_paints=PLATES[pg]
    groups=defaultdict(list)
    for row in db.execute("""select seq,sid,x,y,em,obj,code,uid,cp from evidence
            where doc=1 and page=? and y between ? and ? and rotated=0 order by seq""",
            (pg,low,high)):
        r=dict(row)
        sid=r['sid']
        if not p.shapes[sid]['ops']:
            continue
        assert r['cp'] is not None and p.rows[sid]['cp']==r['cp']
        col=sum(r['x']>=x for x in cuts)
        assert 1<=col<=3
        groups[col,-round(r['y'],1)].append(r)
    entries=[]
    lines=Counter()
    carry=set()
    for (col,y),rs in sorted(groups.items()):
        lines[col]+=1
        ids=[r['sid'] for r in rs]
        assert rs==sorted(rs,key=lambda r:r['x'])
        if 309 in ids:
            assert ids.count(309)==ids.count(314)==1
            start,end=ids.index(309),ids.index(314)
            assert end>start+1
            if pg==23:
                assert start>0 and set(ids[end+1:])<={263,1170}
            else:
                assert start==0 and end<len(ids)-1
            entries.append(dict(id=f'{pg}-{len(entries)+1:03}',pg=pg,lines=[]))
            for j,r in enumerate(rs):
                r['side']='ipa' if start<=j<=end else 'tail' if pg==23 and j>end else 'italic'
        else:
            first=rs[0]['seq']
            assert pg==24 and 314 not in ids and first in CARRY
            prev=entries[-1]['lines'][-1]
            assert prev['rows'][-1]['seq']<first
            if first==1858:
                assert (prev['col'],prev['line'],col,lines[col])==(2,36,3,1)
                assert (prev['rows'][0]['seq'],prev['rows'][-1]['seq'])==(1831,1855)
            else:
                assert prev['col']==col and prev['line']+1==lines[col]
            carry.add(first)
            for r in rs:r['side']='italic'
        entries[-1]['lines'].append(dict(col=col,line=lines[col],rows=rs))
    assert tuple(lines[i] for i in (1,2,3))==counts and len(entries)==n_entries
    assert carry==(CARRY if pg==24 else set())
    assert sum(len(rs) for rs in groups.values())==n_paints
    return entries


def plates(db,p,cm):
    entries=[];ledger=[];parts=[];keys=set();ids=set()
    old={(r['page'],r['seq']):r['reading_id'] for r in db.execute(
        'select page,seq,reading_id from reading_parts where doc=1 and page in (23,24)')}
    for pg in PLATES:
        for entry in read_plate(db,p,pg):
            rows=list(chain.from_iterable(line['rows'] for line in entry['lines']))
            entry['rows']=rows
            eid=entry['id']
            locations=[]
            for i,line in enumerate(entry['lines']):
                col,num=line['col'],line['line']
                locations.append(f'{col}/{num}')
                for r in line['rows']:
                    q,s=r['seq'],r['sid']
                    assert r['cp'] in cm and (pg,q) not in keys
                    keys.add((pg,q));ids.add(s)
                    parts.append([eid,1,pg,col,num,int(i>0),r['side'],q,s,u(r['cp']),
                                  r['x'],r['y'],r['em'],r['uid'],r['obj'],f"0x{r['code']:02X}",old.get((pg,q),'')])
            def values(side,field):
                return packed(r[field] for r in rows if r['side']==side)
            ledger.append([eid,1,pg,pg+80,'italic-ipa' if pg==23 else 'ipa-italic',
                           packed(locations),len(locations)-1,values('italic','sid'),
                           values('ipa','sid'),values('tail','sid'),packed(r['seq'] for r in rows),
                           packed(r['sid'] for r in rows),packed(u(r['cp']) for r in rows)])
            entries.append(entry)
    assert len(keys)==len(parts)==1468 and len(ids)==424 and len(old.keys() & keys)==14
    assert len(entries)==181 and TABLE<=ids
    tsv('romance','entry_id doc page printed_page direction column_line continuation_count italic_ids ipa_ids tail_ids paint_seq shape_ids display_codes',ledger)
    tsv('romance-parts','entry_id doc page column_no line_no continuation side seq shape_id display_code x_pt y_pt em_pt slot_id font_object byte reading_id',parts)
    return entries

"""Local plate references in MAIN. Position is evidence, not a universal decoding."""
import sqlite3
from collections import defaultdict, Counter
from plan import Plan, WORK, TONE_ROWS, LEVELS, u, ROOT, read

# Group and superscript at the foot of the plate, read visually. The last
# column in panels one and two is repeated at the start of the next panel.
PLACES=[
 'bilabial|bilabial rounded|palatalized bilabial|uvularized bilabial|labial-apical',
 'labiodental|labiodental rounded|palatalized labiodental|uvularized labiodental|dental–bilabial',
 'pre-dental|pro-dental|dental|dental rounded|labiodentalized dental|uvularized dental|denti-alveolar',
 'alveolar|alveolar rounded|labiodentalized alveolar|alveo-prevelar|velarized alveolar|uvularized alveolar',
 'apico-postalveolar|apico-postalveolar rounded|velarized apico-postalveolar|velarized apico-postalveolar rounded|apico-palatal|apico-palatal rounded',
 'postalveo-palatal|postalveo-palatal protruded|postalveo-palatal over-rounded|velarized postalveolar|velarized postalveolar protruded',
 'prepalatal|bilabialized prepalatal|prepalatal rounded|labiodentalized palatal',
 'palatal|palatal rounded|uvularized palatal|postpalatal|postpalatal rounded',
 'prevelar|prevelar rounded|postalveolar prevelar rounded|provelar|provelar rounded',
 'velar|velar rounded|velar–bilabial|labiodentalized velar|velar–dental/alveolar|uvulo-postalveolarized velar rounded',
 'uvular|uvular rounded|pharyngealized uvular|pharyngealized uvular rounded',
 'prepharyngeal|pharyngeal|pharyngeal rounded',
 'laryngeal|laryngeal rounded']
COLS=[(f'{i}.{j}',v) for i,s in enumerate(PLACES) for j,v in enumerate(s.split('|'),1)]
ROWS=['semi-nasal +','nasal +','stop −','stop +','stop-strictive −','stop-strictive +',
      'grooved stop-strictive −','grooved stop-strictive +','constrictive −','constrictive +',
      'grooved constrictive −','grooved constrictive +','approximant −','approximant +',
      'lateralized approximant +','trill +','constrictive trill −','constrictive trill +',
      'tap +','flap +','lateral +','lateral constrictive −','lateral constrictive +',
      'unilateral +','semilateral +','lateral tap +']
# Baseline bands derived from the printed horizontal rules. y in points from bottom.
BASE=[612,591,570,549,528,507,486,466,445,424,403,382,361,341,321,300,279,258,237,217,194,174,154,134,117,98]
PANELS={92:(190.0,19.01,0,18,0),93:(104.2,18.07,17,23,1.2),94:(110.2,18.04,39,24,-1.1)}

def page_events(db,p,pg):
    for seq,uid,x,y,em,rot in db.execute('select seq,uid,x,y,em,rotated from occurrences where doc=1 and page=? order by seq',(pg,)):
        r=p.src[uid];sid=r['sid'];sh=p.shapes[sid]
        xx=[v[-2] for _,v in sh['ops']]
        center=x+(min(xx)+max(xx))/2000*em if xx else x
        yield seq,uid,sid,center,y,rot

def consonants(db,p):
    assert len(COLS)==63 and len(BASE)==len(ROWS)
    result=[]
    for pg,(left,step,start,n,offset) in PANELS.items():
        cells=defaultdict(list)
        for seq,uid,sid,x,y,rot in page_events(db,p,pg):
            if rot or not (left<=x<left+step*n and 90+offset<=y<625+offset):continue
            if not p.shapes[sid]['ops']:continue
            j=int((x-left)/step);i=min(range(len(BASE)),key=lambda i:abs(BASE[i]+offset-y))
            cells[i,j].append((x,seq,uid,sid,y))
        for (i,j),group in sorted(cells.items()):
            group.sort(key=lambda item:item[1])
            kept=[];overprints=[]
            for item in group:
                if any(g[3]==item[3] and abs(g[0]-item[0])<.01 and abs(g[4]-item[4])<.01 for g in kept):
                    overprints.append(item[1])
                else:kept.append(item)
            group=sorted(kept)
            col,place=COLS[start+j]
            result.append(dict(page=pg,row=i+1,place_code=col,manner='stop (spans −/+)' if pg==94 and col in ('12.1','12.2') and i==3 else ROWS[i],place=place,
                        seq=[g[1] for g in group],uid=[g[2] for g in group],sid=[g[3] for g in group],
                        overprints=overprints))
    return result

def audit(db,p):
    seqs={seq:sid for seq,uid,sid,x,y,rot in page_events(db,p,2)}
    for k,sid in enumerate(LEVELS):
        assert (seqs[1160+2*k],seqs[1161+2*k])==(sid,910)
    for ref in read(ROOT/'NPT-proof'/'SimonCani-NPT-map.json')['entries']:
        assert any(p.src[uid]['font']==ref['pdf_font'] and p.src[uid]['code']==int(ref['pdf_code'],16)
                   for seq,uid,sid,x,y,rot in page_events(db,p,ref['pdf_page']))
    events=list(page_events(db,p,180))
    for y0,target in zip([469.5,417.4,364.9],TONE_ROWS):
        sids=[sid for x,sid in sorted((x,sid) for _,_,sid,x,y,_ in events if abs(y-y0)<.5)]
        assert sids==[v for sid in target for v in (309,sid,314)],sids
    result=consonants(db,p)
    assert sum(len(c['overprints']) for c in result)==10
    return result

if __name__=='__main__':
    p=Plan();db=sqlite3.connect(WORK/'pages.sqlite')
    cells=audit(db,p)
    print('Cells by panel',Counter(c['page'] for c in cells))
    print('Cell sizes',Counter(len(c['sid']) for c in cells))
    ids={s for c in cells for s in c['sid']}
    print('Distinct shapes',len(ids),Counter(p.rows[s]['source'] for s in ids))
    print('Outside',[(s,p.m[s][0][0]) for s in sorted(ids) if not p.rows[s]['source']])
    keys=defaultdict(list)
    for c in cells:keys[c['row'],c['place_code']].append(c['sid'])
    print('Overlaps',[(k,v) for k,v in keys.items() if len(v)>1 and v[0]!=v[1]])

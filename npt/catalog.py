"""Export auditable source records and an offline proof using actual page pixels."""
import base64,csv,json,sqlite3,unicodedata as ud
from collections import defaultdict,Counter
from urllib.parse import quote
from plan import Plan,WORK,ROOT,OUT,PDFS,chapter,u,TONE_SLOTS,LEVELS,IPA_TEXT
from scan import read,sha
from charts import audit
from reading import NOTES, export_readings
from scope_parts import TABLE, CELLS, ITALIC
from contrast_draw import RIGHT,ALTERNATES
from snippets import firsts
import print_map
from fontTools.ttLib import TTFont

def tsv(name,keys,rows):
    with (OUT/(name+'.tsv')).open('w',encoding='utf-8-sig',newline='') as f:
        w=csv.writer(f,delimiter='\t',lineterminator='\n')
        w.writerow(keys.split())
        for row in rows:w.writerow(row)
def packed(values):return ' '.join(str(k) for k in values)
def pending_forms(p,db):
    """All remaining study-only occurrences, retaining both PDF order and ink ID."""
    entries=db.execute('''
        select e.sid,e.doc,e.page,e.seq,e.subset,e.obj,e.code,e.raw,e.rotated,
               r.id,r.reference,r.label,r.kind
        from evidence e
        left join reading_parts part using(doc,page,seq,sid)
        left join readings r on r.id=part.reading_id
        where e.source='PDF'
        order by e.sid,e.doc,e.page,e.seq
    ''').fetchall()
    counts=Counter(r[0] for r in entries)
    assert set(counts)=={r['id'] for r in p.rows if r['source']=='PDF'}
    table=[]
    for sid,doc,page,q,subset,obj,code,raw,rotated,rid,ref,label,kind in entries:
        cp=p.rows[sid]['cp']
        assert cp is not None
        table.append([sid,u(cp),counts[sid],p.shapes[sid]['width'],doc,chapter(doc,page),page,q,
                      subset,obj,f'0x{code:02X}',packed(u(ord(c)) for c in raw),rotated,
                      rid or '',ref or '',label or '',kind or '未逐处标注'])
    tsv('remaining','shape_id study_code occurrences width doc chapter page seq subset object byte extracted_as rotated reading_id reference label kind',table)
    print('Study-only forms',len(counts),'paints',len(entries))

def proofdata(p,db):
    stats=read(WORK/'builds.json')
    fonts=[]
    for config,path in zip(stats,[OUT/'SimonCani-NPT.otf',WORK/'SimonCani-Study.otf']):
        assert sha(path.read_bytes())==config['sha256']
        fonts.append(TTFont(path).getBestCmap())
    assert len(fonts)>0
    main=fonts[0]
    assert len(set((r['doc'],r['obj'],r['code']) for r in p.src))==len(p.src)
    first=firsts()
    counts=defaultdict(list)
    for uid,page,n in db.execute('select uid,page,count(*) from occurrences group by uid,page order by uid,page'):
        counts[uid].append([page,n])
    assert all(sum(n for page,n in counts[r['uid']])==r['count'] for r in p.src)
    panels=audit(db,p)
    ties=defaultdict(list);slotsets=defaultdict(set)
    keys=defaultdict(list)
    for c in panels:
        key=(c['row'],c['place_code'])
        keys[key].append(c['sid'])
        for sid,uid in zip(c['sid'],c['uid']):
            desc=f"10.1 / {c['place_code']} / {c['place']} / {c['manner']}"
            if desc not in ties[sid]:ties[sid].append(desc)
            slotsets[sid].add(uid)
    assert all(v[0]==v[-1] for v in keys.values())
    assert len(panels)==603 and len(keys)==567
    def cps(c):return [u(p.rows[s]['cp']) for s in c['sid']]
    def inmain(c):return all(p.rows[s]['cp'] in main for s in c['sid'])
    tsv('contoids','pdf_page row place_code place manner paint_seq slot_ids shape_ids display_codes all_in_NPT overprint_seq',
        ([c['page'],c['row'],c['place_code'],c['place'],c['manner'],packed(c['seq']),packed(c['uid']),
          packed(c['sid']),packed(cps(c)),int(inmain(c)),packed(c['overprints'])] for c in panels))
    tsv('tones','pdf_page figure row.column shape_id display_code source',
        ([180,'12.3',pos,sid,u(p.rows[sid]['cp']),p.rows[sid]['source']] for sid,pos in TONE_SLOTS.items()))
    # No raw text fields in TSV. Some of the byte-decoded values look like
    # spreadsheet formulas, whitespace or control characters.
    locations=[];slotdata=[];incidence=defaultdict(Counter);chapters=defaultdict(set)
    for r,rec in zip(p.src,first):
        uid=r['uid'];sid=r['sid'];d,pg,seq,i,x,y,em,rot=rec
        assert i==uid and pg==r['first'] and d==r['doc']
        raw=r['raw'];rawcode=packed(u(ord(k)) for k in raw)
        places=counts[uid]
        for page,n in places:
            ch=chapter(d,page);incidence[sid][ch]+=n;chapters[ch].add(sid)
        locations.append([uid,sid,d,r['obj'],r['font'],'0x%02X'%r['code'],r['name'],rawcode,r['count'],pg,seq,x,y,em,rot,
                          packed(f'{page}={n}' for page,n in places)])
        slotdata.append([d,r['obj'],r['font'],'0x%02X'%r['code'],r['name'],raw,r['count'],pg,seq,x,y,rot,places])
    tsv('sources','slot_id shape_id doc font_object subset byte glyph_name extracted_as occurrences first_pdf_page first_paint_seq x_pt y_pt em_pt rotated page_counts',locations)
    db.executescript('''
        drop view if exists evidence;
        drop table if exists slots;
        drop table if exists decisions;
        create table slots(uid integer primary key, sid int,doc int,obj int,subset text,code int,gname text,raw text);
        create table decisions(sid integer primary key,cp int,source text,status text,chart_text text);
        create view evidence as select o.doc,o.page,o.seq,o.x,o.y,o.em,o.rotated,o.uid,
            s.sid,s.obj,s.subset,s.code,s.gname,s.raw,d.cp,d.source,d.status,d.chart_text
            from occurrences o join slots s using(uid) join decisions d using(sid);
        create index slotshape on slots(sid);
        create index slottext on slots(raw);
    ''')
    db.executemany('insert into slots values(?,?,?,?,?,?,?,?)',([r[k] for k in ('uid','sid','doc','obj','font','code','name','raw')] for r in p.src))
    db.executemany('insert into decisions values(?,?,?,?,?)',([r[k] for k in ('id','cp','source','status','text')] for r in p.rows))
    db.commit()
    assert db.execute('select count(*) from evidence').fetchone()[0]==sum(b['occurrences'] for b in p.books)
    export_readings(p,db,main)
    pending_forms(p,db)
    data=[];rows=[]
    for r in p.rows:
        sid=r['id'];sh=p.shapes[sid];cp=r['cp'];status=r['status'];source=r['source']
        if cp is not None:
            assert (cp in main)==(source!='PDF')
            if len(fonts)==2:assert cp in fonts[1]
        refs=ties.get(sid,[])[:]
        if sid in TONE_SLOTS:refs.insert(0,'12.3 / '+TONE_SLOTS[sid])
        if sid in p.vowels:
            slot=p.vowels[sid][1]
            refs.insert(0,'8.3 / '+slot+' · 书中 '+slot[::-1])
        if sid in p.half_bases:
            c,slot=p.vowels[p.half_bases[sid]]
            refs.insert(0,'8.10 / 8.21 · 半圆唇 '+slot+' · '+u(c)+' + U+032E，启用 ss01')
        if sid in IPA_TEXT or sid in LEVELS or 837<=sid<=965:refs.insert(0,'7.1')
        if sid in LEVELS:refs.append('与 #910 连用时为 '+u(ord(LEVELS[sid]))+' '+LEVELS[sid])
        if sid==910:refs.append('调符竖杆，须结合前一部件')
        if sid in NOTES:refs.append(NOTES[sid])
        if sid==944:refs.append('图中为搭嘴音。普通标点须按上下文核对。')
        if sid in RIGHT:refs.append('§7.40 · 右侧文字 '+RIGHT[sid]+(' + ss05' if sid in ALTERNATES else ''))
        if sid in TABLE:refs.insert(0,'§7.32 · 两张对照表见 romance.html')
        if sid in ITALIC.values():refs.append('斜体小写 · '+next(k for k,v in ITALIC.items() if v==sid)+' + ss04')
        if sid in CELLS:refs.append('图 4.4 · 发声图格')
        if sid in print_map.COVER:
            refs.append('封面 · '+p.by[sid][0]['font'].split('+')[-1])
        elif sid in print_map.ALL:
            tag=print_map.tag_for(sid)
            refs.append(print_map.ROLE[sid]+(' · '+tag if tag else ''))
            if 2138<=sid<=2144:refs.append('§9.27 · 希腊文拼法待核，参看原例及拉丁转写。')
        if sid==321:refs.append('FIRST 第 8 页，提取为 ì，纸面为 í，勿按提取值替换。')
        if sid==333:refs.append('章号缩写，例如 FIRST 第 9 页 Ch 4')
        if sid==201:refs.append('此例用作右单书名号形引号')
        matches=[v[sid][0] for v in (p.o,p.m,p.g,p.s)]
        targets=packed(u(ord(t)) for t in r['text'])
        rows.append([sid,sh['sha256'],sh['width'],sum(incidence[sid].values()),len(p.by[sid]),packed(sorted(incidence[sid])),
            status,source,u(cp),int(cp in main),targets,' | '.join(refs),
            *[v for candidate in matches for v in candidate]])
        strokes=sh['ops']
        xs=[v[-2] for _,v in strokes] or [0];ys=[v[-1] for _,v in strokes] or [0]
        cx=(min(xs)+max(xs))//2
        span=max(max(xs)-min(xs)+150,2*max(530,max(ys)-200,200-min(ys))+60)
        box=[cx-span/2,-200-span/2,span,span]
        path=''.join(k.upper()+packed(v) for k,v in strokes)
        ids=sorted((s['uid'] for s in p.by[sid]),key=lambda k:k not in slotsets[sid])
        data.append(dict(i=sid,c=cp,code=u(cp),s=status,f=source,t=r['text'],refs=refs,
                         path=path,box=packed(box),ids=ids,match=matches))
    tsv('glyphs','shape_id hash width total slots chapters status source display_code in_NPT text_codes chart_notes OTF score_O width_O SFD001 score_1 width_1 SFD002 score_2 width_2 Sophonetica score_S width_S',rows)
    urls=['../../'+quote(path.relative_to(ROOT).as_posix()) for path in PDFS]
    info=dict(slots=slotdata,rows=data,books=p.books,urls=urls,study=len(fonts)==2)
    print('10.1',len(keys),'unique cells;',sum(inmain(c) for c in panels),'of 603 in main;',len(ties),'shapes')
    print('sources',Counter(r['source'] for r in p.rows))
    for ch,ids in sorted(chapters.items()):
        print(ch,len(ids),sum(p.rows[i]['cp'] in main for i in ids),sum(p.rows[i]['source']=='PDF' for i in ids),
              sum(p.rows[i]['source']=='' for i in ids))
    return info

def make():
    p=Plan()
    with sqlite3.connect(WORK/'pages.sqlite') as db:data=proofdata(p,db)
    snippets=read(WORK/'snippets.json')
    assert len(snippets)==len(p.src)
    src=(OUT/'review.template.html').read_text('utf8')
    def packedjs(x):return json.dumps(x,ensure_ascii=False,separators=(',',':')).replace('<','\\u003c')
    def font(path):return base64.b64encode(path.read_bytes()).decode('ascii')
    html=src.replace('@@FONT@@',font(OUT/'SimonCani-NPT.otf')).replace('@@STUDY@@',font(WORK/'SimonCani-Study.otf') if data['study'] else '')
    html=html.replace('@@DATA@@',packedjs(data)).replace('@@CROPS@@',packedjs(snippets))
    (WORK/'review.html').write_text(html,encoding='utf8')
    print('Local proof',len(html),'characters')
if __name__=='__main__':make()

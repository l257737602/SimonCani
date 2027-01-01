"""Offline read-back check of the English HTML, TSV, ZIP, SVG, source index and font."""
import argparse, base64, csv, hashlib, json, re, sqlite3, zipfile
from collections import Counter, defaultdict
from contextlib import closing
from pathlib import Path
from fontTools.ttLib import TTFont
from fontTools.pens.boundsPen import BoundsPen
from lxml import etree as ET

WORK=Path(__file__).resolve().parent/'work'
OUT=WORK/'english'
REPORT=OUT/'checks.json'
NS='{http://www.w3.org/2000/svg}'
def verify():
    paths=[OUT/n for n in ('NPT-English.html','NPT-English-Figures.zip','inventory.json','figures.tsv')]
    html,bundle,index,tsv=paths
    fontfile=WORK/'SimonCani-NPT-Main.otf'
    raw=html.read_text('utf8')
    info=json.loads(raw.split('<script id="corpus" type="application/json">')[1].split('</script>')[0])
    assert base64.b64encode(fontfile.read_bytes()).decode() in raw
    del raw
    figs=json.loads(index.read_text('utf8'))
    pages=info['pages']
    assert len(pages)==len({p['id'] for p in pages})==361
    assert figs==info['figs'] and len(figs)==len({f['id'] for f in figs})==303
    with tsv.open(encoding='utf-8-sig',newline='') as stream:
        grid=list(csv.DictReader(stream,delimiter='\t'))
    assert len(grid)==len(figs)
    onpage=defaultdict(list)
    byid={}
    for f,r in zip(figs,grid):
        assert (r['书签'],r['图组'],r['绘制序号'],r['中文处理建议'],r['英文图稿'])==(f['id'],f['key'],f['ranges'],f['method'],'SVG/'+f['id']+'.svg')
        onpage[f['source'],f['page']].append(f)
        byid[f['id']]=f
    for v in ('First','Main','22'):
        with (WORK/f'NPT-{v}.tsv').open(encoding='utf-8-sig',newline='')as stream:
            bookmarks={r['bookmark']:int(r['pdf_page']) for r in csv.DictReader(stream,delimiter='\t') if r['bookmark']}
        for p in pages:
            if p['vol']==v:assert bookmarks[p['mark']]==p['q']
        for f in figs:
            if f['volume']==v:
                assert all(bookmarks[k]==f['book_page']for k in f['marks'])
                if f['caption_ref']:assert f['caption_ref'] in bookmarks
    ff=TTFont(fontfile)
    glyphs=ff.getGlyphSet()
    cmap=ff.getBestCmap()
    bounds={}
    stats=Counter()
    sids=set()
    uses=defaultdict(set)
    types=Counter(r['kind'] for r in figs)
    def inspect(blob,view,expected,rows,marks,key,fragment=None):
        doc=ET.fromstring(blob)
        assert doc.tag==NS+'svg'
        assert list(map(float,doc.get('viewBox').split()))==view
        assert not doc.findall('.//'+NS+'image') and not doc.findall('.//'+NS+'use')
        if fragment is not None:assert fragment.encode() in blob
        name='blocks' if key else 'pages'
        seen=[]
        stats[name+'_paths']+=sum(1 for _ in doc.iter(NS+'path'))
        L,T,W,H=view
        for elem in doc.iter(NS+'text'):
            stats[name+'_text_objects']+=1
            i=int(elem.get('data-s'))
            xs=list(map(float,elem.get('x').split()))
            y=float(elem.get('y'))
            e=float(elem.get('font-size'))
            assert len(xs)==len(elem.text)
            a,b,c,d,u,v=map(float,elem.get('transform','matrix(1 0 0 1 0 0)')[7:-1].split())
            for j,(x,ch) in enumerate(zip(xs,elem.text),i):
                seen.append(j)
                seq,x0,y0,em,sid,cp,chart=rows[j]
                assert seq==j and ch==(chr(cp) if cp is not None else chart),(key,j,sid)
                assert marks.get(j)==elem.get('data-f')
                assert abs(e-em)<.001 and abs(a*x+c*y+u-x0)<.06 and abs(842-b*x-d*y-v-y0)<.06
                if cp is None:
                    assert 'ar' in elem.get('class','').split()
                    stats['cover_arial']+=1
                    continue
                assert cp in cmap
                if not key:continue
                sids.add(sid)
                uses[sid].add(key)
                if cp not in bounds:
                    pen=BoundsPen(glyphs)
                    glyphs[cmap[cp]].draw(pen)
                    bounds[cp]=pen.bounds
                if not bounds[cp]:continue
                left,bottom,right,top=bounds[cp]
                stats['visible_block_paints']+=1
                for dx,dy in ((left,bottom),(right,top),(left,top),(right,bottom)):
                    X=x+dx*e/1000
                    Y=y-dy*e/1000
                    assert L-.01<=a*X+c*Y+u<=L+W+.01 and T-.01<=b*X+d*Y+v<=T+H+.01,(key,j,'crop')
        assert seen==sorted(expected),(key,len(seen),len(expected))
        stats[name]+=1
        stats[name+'_paints']+=len(seen)
    with closing(sqlite3.connect((WORK/'pages.sqlite').as_uri()+'?mode=ro',uri=True))as db,zipfile.ZipFile(bundle)as z:
        assert z.read(fontfile.name)==fontfile.read_bytes()
        assert z.read(tsv.name)==tsv.read_bytes()
        assert len(z.namelist())==len(pages)+len(figs)+3 and z.testzip() is None
        for p in pages:
            dp=(p['d'],p['p'])
            rows=list(db.execute('select seq,x,y,em,sid,cp,chart_text from evidence where doc=? and page=? order by seq',dp))
            assert len(rows)==p['n']
            members={}
            for f in onpage[dp]:
                ns=[n for i,j in re.findall(r'(\d+)-(\d+)',f['ranges']) for n in range(int(i),int(j)+1)]
                assert len(ns)==len(set(ns))==f['paints'] and members.keys().isdisjoint(ns)
                members.update(dict.fromkeys(ns,f['id']))
                l,b,r,t=f['box']
                inspect(z.read('SVG/'+f['id']+'.svg'),[l,842-t,r-l,t-b],ns,rows,members,f['id'])
            inspect(z.read('Pages/'+p['id']+'.svg'),[0,0,595,842],range(len(rows)),rows,members,None,p['body'])
    assert stats['pages_paints']==874279 and stats['blocks_paints']==54838
    assert stats['blocks']==303 and stats['pages']==361
    assert len([sid for sid,keys in uses.items() if 'MAIN_59_2810'in keys])==43
    return {'scope':'NPT 0–14, 22 · E02 + E02a','source_pages':[90,227,26,18],
            'group_count':len(set(f['key']for f in figs)),
            'block_kinds':dict(types),'blocks_with_labels':types['plate']+types['table'],
            'proposed_zh':dict(Counter(f['method'] for f in figs)),
            **dict(stats),'distinct_block_shapes':len(sids),'clipped_glyphs':0,'missing_cmap':0,
            'source_checks':'Characters, sequence indices, sizes, coordinates (0.06 pt), crop bounds, embedded font, original bookmarks, ZIP CRC, HTML / page SVG match.',
            'limits':'No semantic or human visual certification. Page design and figure text remain in English. Arial on the cover uses system fonts.',
            'sha256':{p.name:hashlib.sha256(p.read_bytes()).hexdigest() for p in [*paths,fontfile]}}
if __name__=='__main__':
    parser=argparse.ArgumentParser()
    parser.add_argument('--report',action='store_true')
    args=parser.parse_args()
    summary=verify()
    if args.report:REPORT.write_text(json.dumps(summary,ensure_ascii=False,indent=2)+'\n',encoding='utf8',newline='\n')
    else:assert summary==json.loads(REPORT.read_text('utf8'))
    print(json.dumps({k:v for k,v in summary.items()if k!='sha256'},ensure_ascii=False))

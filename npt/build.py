"""Build local research fonts from upstream e7e6e68. No writes to upstream files."""
import argparse,unicodedata as ud
from fontTools.ttLib import TTFont
from fontTools.pens.t2CharStringPen import T2CharStringPen
from fontTools.pens.boundsPen import BoundsPen
from plan import Plan,ROOT,OUT,WORK,sha,u,BREVE_CENTRES
from match import fromsfd,Recorder
from scan import write
from layout import layout
import draw
from components import compose
from phone_draw import draw_phone
from stop_draw import draw_stop
from appendix_draw import draw_appendix
from sign_draw import draw_sign
from finish_draw import draw_finish
from phonic_draw import draw_phonic
from series_draw import draw_series
from scope_parts import SLICES as SCOPE,EXAMPLES
from scope_draw import draw_scope
import print_draw,print_map

def name_for(c):
    return 'uni%04X'%c if c<65536 else 'u%05X'%c

def build(p,donors,study=False):
    family='SimonCani Study' if study else 'SimonCani NPT'
    file=(WORK if study else OUT)/('SimonCani-Study.otf' if study else 'SimonCani-NPT.otf')
    f=TTFont(ROOT/'SimonCani.otf',recalcTimestamp=False)
    cm=dict(f.getBestCmap()); order=list(f.getGlyphOrder())
    cff=f['CFF '].cff;top=cff[0];cs=top.CharStrings
    def add(cp,w,ops):
        if cp in cm:raise ValueError(('codepoint collision',u(cp)))
        nm=name_for(cp)
        if nm in cs.charStrings:nm+='.npt'
        assert nm not in cs.charStrings and len(ops)
        w=round(w)
        pen=T2CharStringPen(w-top.Private.nominalWidthX,None)
        active=False
        for op,v in ops:
            if op=='m':
                if active:pen.closePath()
                pen.moveTo(tuple(v));active=True
            elif op=='l':pen.lineTo(tuple(v))
            elif op=='c':pen.curveTo(tuple(v[:2]),tuple(v[2:4]),tuple(v[4:]))
            else:raise ValueError(op)
        if active:pen.closePath()
        ch=pen.getCharString(private=top.Private,globalSubrs=cff.GlobalSubrs)
        bp=BoundsPen(None);ch.draw(bp)
        if not bp.bounds:raise ValueError(nm+' no ink')
        cs.charStrings[nm]=len(cs.charStringsIndex)
        cs.charStringsIndex.append(ch)
        top.charset.append(nm);order.append(nm)
        f['hmtx'].metrics[nm]=(w,round(bp.bounds[0]))
        cm[cp]=nm
    # Keep all 0.150 main glyph IDs, including the extra combining marks.
    # The Study family retains its own earlier order for existing proofs.
    appended=[]
    for row in p.rows:
        sid=row['id'];cp=row['cp'];source=row['source']
        if sid in SCOPE or sid in print_map.ALL:continue
        if cp is None or source=='OTF' or sid in (838,843):continue
        if cp in cm:raise ValueError(('duplicate',sid,cp))
        if source=='OTF-unencoded':
            cm[cp]=p.o[sid][0][0]
            continue
        if source=='PDF':
            raise ValueError(('unimplemented form',sid))
        elif source in ('001-finish','002-finish','finish-drawn'):
            w,ops=draw_finish(sid,donors)
            assert w==p.shapes[sid]['width']
            if not study:
                appended.append((cp,w,ops))
                continue
        elif source in ('001-redrawn','OTF+001'):
            w,ops=draw_phone(sid,donors['001'],p)
            assert w==p.shapes[sid]['width']
        elif source in ('001-parts','001-joins'):
            w,ops=draw_stop(sid,donors['001'])
            assert w==p.shapes[sid]['width']
        elif source in ('001-appendix','appendix-drawn'):
            w,ops=draw_appendix(sid,donors['001'])
            assert w==p.shapes[sid]['width']
        elif source in ('001-phonic','phonic-drawn'):
            w,ops=draw_phonic(sid,donors['001'])
            assert w==p.shapes[sid]['width']
        elif source in ('001-sign','sign-drawn'):
            w,ops=draw_sign(sid,donors['001'])
            assert w==p.shapes[sid]['width']
        elif source in ('001-series','series-drawn'):
            w,ops=draw_series(sid,donors['001'])
            assert w==p.shapes[sid]['width']
        elif source=='001-composed':
            w,ops=compose(sid,donors['001'])
        elif source=='OTF-composed':
            base=p.half_bases[sid]
            sh=p.shapes[sid];body=p.shapes[base]
            # Both parts come from the upstream OTF. Check the original base
            # against the page separately, before synthesizing a new outline.
            assert sh['width']==body['width'] and sh['ops'][:len(body['ops'])]==body['ops']
            gs=p.otf.getGlyphSet()
            name=p.cm[p.vowels[base][0]]
            w=gs[name].width
            assert w==sh['width'] and p.otf['head'].unitsPerEm==1000
            bp=Recorder(gs,1);gs[name].draw(bp)
            mp=Recorder(gs,1);gs[p.cm[0x32e]].draw(mp)
            xs=[v[-2] for op,v in mp.ops]
            shift=BREVE_CENTRES[sid]-(min(xs)+max(xs))/2
            ops=bp.ops+[(op,tuple(v+shift if i%2==0 else v for i,v in enumerate(vs))) for op,vs in mp.ops]
        elif source=='draw':
            w,ops=draw.variant(sid)
        elif source=='001-width':
            name,score,_=p.m[sid][0]
            _,ops=donors['001'][name]
            sh=p.shapes[sid]
            assert score>=.997
            def center(contours):
                xx=[v[-2] for _,v in contours]
                return (min(xx)+max(xx))/2
            dx=center(sh['ops'])-center(ops)
            w=sh['width']
            ops=[(op,tuple(v+dx if j%2==0 else v for j,v in enumerate(vs))) for op,vs in ops]
        else:
            best=p.m[sid][0] if source=='001' else p.g[sid][0]
            assert best[1]>=.995 and abs(best[2]-p.shapes[sid]['width'])<=1
            w,ops=donors[source][best[0]]
        if sid==244:
            assert cp==0x2013 and source=='001' and w==515 and p.m[sid][0][1]==1
            # Add after both old inventories, including 0.150's extra marks.
            continue
        if cp==0x203f:
            add(0x35c,0,[(op,tuple(v-w/2 if j%2==0 else v for j,v in enumerate(vs))) for op,vs in ops])
        if 0x300<=cp<=0x36f:
            w=0
        add(cp,w,ops)
    for cp,w,ops in draw.extras():add(cp,w,ops)
    for cp,w,ops in appended:add(cp,w,ops)
    add(0x2013,*donors['001'][p.m[244][0][0]])
    # Append only. Both families retain the glyph order of their 0.160 builds.
    for sid in sorted(SCOPE,key=lambda s:(s in EXAMPLES,s)):
        w,ops=draw_scope(sid,donors)
        assert w==p.shapes[sid]['width']
        add(p.rows[sid]['cp'],w,ops)
    from input_plan import draw_forms
    draw_forms(p,cm,cs,add)
    print_draw.append_forms(p,donors,add)
    for sid,ch in print_map.ALIAS.items():
        assert ord(ch) not in cm
        cm[ord(ch)]=cm[p.rows[sid]['cp']]
    for c in (0x31a,0x334,0x335,0x359):
        nm=cm[c];f['hmtx'].metrics[nm]=(0,f['hmtx'][nm][1])
        # Set the Type 2 advance too. These original marks start with width.
        ch=cs[nm];ch.decompile()
        ch.program[0]=-top.Private.nominalWidthX
        ch.bytecode=None
    cm[160]=cm[32]
    # Same ink for the NFC spelling and the fixed study address. Leave
    # y plus U+0323 alone, even in a run that contains this example.
    assert 0x1e8f not in cm and p.rows[1476]['cp']==0xf05c4
    cm[0x1e8f]=cm[0xf05c4]
    # MAIN p.20, §7.28. Pair the book's two intermediate tone heights.
    # Keep the 0.100 shape address working for existing documents.
    assert 0xe8fa not in cm and p.rows[985]['cp']==0xf03d9 and p.rows[1122]['cp']==0xe8fb
    cm[0xe8fa]=cm[0xf03d9]
    f.setGlyphOrder(order)
    for ct in f['cmap'].tables:
        if ct.isUnicode():ct.cmap={c:n for c,n in cm.items() if ct.format==12 or c<65535}
    f['maxp'].numGlyphs=len(order);top.numGlyphs=len(order)
    assert len(order)==len(top.charset)==len(set(order))
    postname=family.replace(' ','-')
    changes={1:family,2:'Regular',3:'0.190;NPT;'+postname,4:family,5:'Version 0.190',6:postname,
             10:'Local research build from SimonCani e7e6e68 by Giancarlo Antonino Antonucci. Added NPT coverage and layout. Provisional PUA values.'+
                (' Alternate family name for older proof documents.' if study else ''),
             13:'Upstream SimonCani is CC BY-SA 4.0. Changes under the same terms. Verify third-party rights separately.',
             14:'https://creativecommons.org/licenses/by-sa/4.0/'}
    for k,v in changes.items():
        for platform,encoding,lang in [(1,0,0),(3,1,0x409)]:f['name'].setName(v,k,platform,encoding,lang)
    top.FamilyName=family;top.FullName=family;top.version='0.190';cff.fontNames=[postname]
    f['head'].fontRevision=0.190
    meta=layout(f,cm,p)
    f['OS/2'].recalcUnicodeRanges(f)
    f['OS/2'].usWinAscent=1130;f['OS/2'].usWinDescent=595
    # Keep line spacing governed by typographic metrics where possible.
    if f['OS/2'].version>=4:f['OS/2'].fsSelection|=0x80
    tmp=file.with_suffix('.tmp');f.save(tmp)
    test=TTFont(tmp);assert test.getBestCmap()==cm
    assert set(p.cm.items())<=set(cm.items())
    assert test.getGlyphOrder()==order
    assert all(c in cm for c in range(32,127))
    assert all(c in cm for c,slot in p.vowels.values())
    from plan import TONE_SLOTS, IPA_TEXT
    assert all(p.rows[i]['cp'] in cm for i in TONE_SLOTS)
    assert all(ord(c) in cm for t in IPA_TEXT.values() for c in t)
    assert all(ord(c) in cm for c in 'pbtdʈɖcɟkɡqɢʔmɱnɳɲŋɴʙrʀⱱɾɽɸβfvθðszʃʒʂʐçʝxɣχʁħʕhɦʋɹɻjɰlɭʎʟɬɮʘǀǃǂǁɓɗʄɠʛʼʍwɥʜʢʡɕʑɺɧiyɨʉɯuɪʏʊeøɘɵɤoəɛœɜɞʌɔæɐaɶɑɒʰ˞ʷʲˠˤⁿˡ˥˦˧˨˩↘↗')
    gs=test.getGlyphSet()
    for name in order:
        b=BoundsPen(None);gs[name].draw(b)
        assert name=='space' or b.bounds is not None,name
        assert gs[name].width==round(test['CFF '].cff[0].CharStrings[name].width), name
    test.close()
    tmp.replace(file)
    meta.update(family=family,sha256=sha(file.read_bytes()),glyphs=len(order),mapped=len(cm),
                new_public=sum(c not in p.cm and ud.category(chr(c))!='Co' for c in cm),
                new_bmp_private=sum(c not in p.cm and 0xe000<=c<=0xf8ff for c in cm),
                new_supplementary_private=sum(c>=0xf0000 for c in cm))
    print(file.name,meta)
    return meta
if __name__=='__main__':
    arg=argparse.ArgumentParser()
    arg.add_argument('--study',action='store_true',help='Also build the matching Study family for older proof documents.')
    opts=arg.parse_args()
    p=Plan()
    src={k:dict(fromsfd(ROOT/name)) for k,name in [('001','SimonCani 001 phones.sfd'),('002','SimonCani 002 graphs.sfd')]}
    stats=[build(p,src)]
    if opts.study:stats.append(build(p,src,True))
    write(WORK/'builds.json',stats)

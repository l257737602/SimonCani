"""Local, document-specific print forms. Coordinates are in thousandths of an em.

Use NPT glyphs exclusively. The source provides only the placement, advance
and bounding box of a mark. No source outlines are added to the font.
"""
from collections import Counter
import csv
from functools import lru_cache
import unicodedata

from fontTools.pens.boundsPen import BoundsPen
from fontTools.pens.t2CharStringPen import T2CharStringPen
from fontTools.pens.transformPen import TransformPen
from fontTools.ttLib import TTFont

from layout import bounds
import main_ten as ten
from scan import WORK, read

FAMILY = 'SimonCani NPT Main'
FONT = WORK/'SimonCani-NPT-Main.otf'
SOURCE = WORK.parent/'SimonCani-NPT.otf'
# Reserve one block per page. Future transcriptions must not renumber these.
BLOCKS = {19:0xf2000,20:0xf3000,25:0xf4000,26:0xf5000,
          44:0xf6000,60:0xf7000,61:0xf8000,64:0xf9000,
          70:0xfa000,74:0xfb000,150:0xfc000,160:0xfd000}
MARKS = {840,841,842,844,846,874,875,1380,*range(1570,1577)}
# The search spelling gives e.g. the same raising and lowering signs above and
# below. The letter and the exact relative position are preserved in print.
ALIASES = {1380:'\u0320',1570:'\u0308',1571:'\u031d',1572:'\u031f',1573:'\u0320',
           1574:'\u031e',1575:'\u031d',1576:'\u0320',1103:'\u032e'}


def group_size(page,items,i):
    if page not in BLOCKS:
        return 0
    a = items[i]
    if page in (19,20,44,61,70,74,150,160) and i and items[i-1]['sid']==309:
        # An isolated IPA mark after "[" must occupy its own horizontal
        # space. Otherwise GPOS attaches it to the left bracket.
        return int(unicodedata.category(chr(a['cp']))=='Mn')
    if page in (25,26) and i+1<len(items) and items[i+1]['sid'] in (1379,1380,1381,1385):
        return 2
    if page==64 and a['seq']==786:
        assert (a['sid'],items[i+1]['sid'])==(1620,1103)
        return 2
    if page==60 and a['seq']>=1033 and i and items[i-1]['sid']==309:
        j = i+1
        while j<len(items) and items[j]['sid'] in MARKS:
            j += 1
        group = items[i:j]
        # Simple pairs that are Unicode base + combining mark stay editable
        # as two characters. Compose multi-level stacks and spacing parts.
        if len(group)>2 or any(r['sid']>=1570 or r['sid']==1380 for r in group[1:]):
            assert items[j]['sid']==314
            return len(group)
    return 0


def address(page,seq):
    assert 0<=seq<4096
    return BLOCKS[page]+seq


@lru_cache(maxsize=1)
def measurements():
    return read(WORK/'shapes.json')


@lru_cache(maxsize=None)
def ink_bounds(sid):
    # Only the physical centre is used, since NPT's combining marks and
    # the book's spacing forms do not necessarily share their origins.
    pen=BoundsPen(None)
    for op,v in measurements()[sid]['ops']:
        if op=='m':
            pen.moveTo(v)
        elif op=='l':
            pen.lineTo(v)
        else:
            assert op=='c'
            pen.curveTo(v[:2],v[2:4],v[4:])
    return pen.bounds


def ink_center(sid):
    a,b,c,d=ink_bounds(sid)
    return (a+c)/2,(b+d)/2


def build(lines):
    font=TTFont(SOURCE,recalcTimestamp=False)
    assert font['head'].unitsPerEm==1000
    gs=font.getGlyphSet()
    cm=font.getBestCmap().copy()
    cff=font['CFF '].cff
    top=cff[0]
    cs=top.CharStrings
    old=font.getGlyphOrder()[:]
    order=old[:]
    specs={}
    for line in lines:
        for code,(items,search) in line.forms.items():
            assert code not in specs and code not in cm and chr(code) in line.text
            base=ten.anchor(items) if line.page>=96 else items[0]
            advance=measurements()[base['sid']]['width']
            # Two adjacent plus signs to the right of the trill in §10.7.4.
            if line.page==126 and base['seq']==514:
                assert items[-1]['seq']==516
                advance=round(1000*(items[-1]['x']-base['x'])/base['em'])+measurements()[1572]['width']
            recipe=[]
            seen=set()
            for r in items:
                if ten.position(r) in seen:
                    continue
                seen.add(ten.position(r))
                name=cm[r['cp']]
                assert abs(r['em']-base['em'])<.01
                a,b,c,d=bounds(gs,name)
                x,y=ink_center(r['sid'])
                dx=round((r['x']-base['x'])*1000/base['em']+x-(a+c)/2)
                dy=round((r['y']-base['y'])*1000/base['em']+y-(b+d)/2)
                recipe.append((r['sid'],name,dx,dy))
            specs[code]=(line.page,items[0]['seq'],items[-1]['seq'],advance,recipe,search)
    for code,(_,_,_,width,parts,_) in sorted(specs.items()):
        assert width>0
        new=f'u{code:05X}'
        pen=T2CharStringPen(width-top.Private.nominalWidthX,None)
        for sid,name,x,y in parts:
            gs[name].draw(TransformPen(pen,(1,0,0,1,x,y)))
        char=pen.getCharString(private=top.Private,globalSubrs=cff.GlobalSubrs)
        ink=BoundsPen(None)
        char.draw(ink)
        assert ink.bounds and new not in cs.charStrings
        cs.charStrings[new]=len(cs.charStringsIndex)
        cs.charStringsIndex.append(char)
        top.charset.append(new)
        order.append(new)
        font['hmtx'].metrics[new]=(width,round(ink.bounds[0]))
        cm[code]=new
    font.setGlyphOrder(order)
    font['maxp'].numGlyphs=top.numGlyphs=len(order)
    for table in font['cmap'].tables:
        if table.isUnicode() and table.format==12:
            table.cmap=cm.copy()
    psname=FAMILY.replace(' ','-')
    for k,v in {1:FAMILY,3:'0.190;NPT;'+psname,4:FAMILY,6:psname}.items():
        for platform,encoding,lang in ((1,0,0),(3,1,0x409)):
            font['name'].setName(v,k,platform,encoding,lang)
    top.FamilyName=top.FullName=FAMILY
    cff.fontNames=[psname]
    font.save(FONT)
    test=TTFont(FONT)
    assert test.getGlyphOrder()==order and order[:len(old)]==old
    assert test.getBestCmap()==cm
    newgs=test.getGlyphSet()
    with (WORK/'main-forms.tsv').open('w',encoding='utf-8-sig',newline='') as out:
        w=csv.writer(out,delimiter='\t',lineterminator='\n')
        w.writerow(('code','pdf_page','first_seq','last_seq','advance','components_sid@x,y','reading'))
        for code,(page,start,end,width,parts,reading) in sorted(specs.items()):
            name=cm[code]
            boxes=[tuple(a+(x if i%2==0 else y) for i,a in enumerate(bounds(gs,n)))
                   for s,n,x,y in parts]
            a,b,c,d=zip(*boxes)
            # The ramshorn's fractional control points round to integers
            # in Type 2. Allow one unit of the 1,000-unit em per edge.
            expected=(min(a),min(b),max(c),max(d))
            assert max(abs(x-y) for x,y in zip(bounds(newgs,name),expected))<=1
            assert newgs[name].width==width
            w.writerow([f'U+{code:05X}',page,start,end,width,
                        ' '.join(f'{s}@{x},{y}' for s,n,x,y in parts),reading])
    print('MAIN forms by source page',dict(Counter(v[0] for v in specs.values())))
    return cm

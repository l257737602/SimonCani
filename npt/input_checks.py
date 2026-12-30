"""Check the actual compiled print forms against the individual source paints."""
from fontTools.ttLib import TTFont
from plan import OUT,u
from match import Recorder,image,ImageChops
from input_plan import FORMS,SMALL,SUBS,transform
from catalog import tsv

def compare(p,parts):
    font=TTFont(OUT/'SimonCani-NPT.otf')
    cm=font.getBestCmap()
    cs=font['CFF '].cff[0].CharStrings
    table=[]
    for rid,(addr,recipe) in sorted(FORMS.items()):
        group=parts[rid]
        by_id={a['sid']:a for a in group}
        assert len(by_id)==len(group)==len(recipe)
        base=by_id[recipe[0][0]]
        if rid in SMALL:
            # Baseline of the explanatory text or the double brackets.
            x0,y0=base['x'],base['y']-(2.529 if rid<7700 else 3.138)
            em=13.31 if rid<7700 else 12.1
        else:
            x0,y0,em=base['x'],base['y'],base['em']
        original=[]
        for s,x,y,k in recipe:
            stroke=by_id[s]
            actual=((stroke['x']-x0)*1000/em,(stroke['y']-y0)*1000/em,stroke['em']*1000/em)
            assert max(abs(v-w) for v,w in zip(actual,(x,y,k)))<0.6,(rid,s,actual)
            original.append(transform(p.shapes[s]['ops'],*actual))
        printed=[]
        adv=0
        for cp in ([ord('p'),addr] if rid in SUBS else [addr]):
            pen=Recorder(None,1)
            cs[cm[cp]].draw(pen)
            printed.extend(transform(pen.ops,adv,0,1000))
            adv+=font['hmtx'][cm[cp]][0]
        # Same baseline and same fixed origin for both images. No individual
        # centring of the marks or the combined outline.
        def raster(ops):return image(ops,.5,(1000,960),origin_x=400)
        a=raster(original[0])
        for component in original[1:]:
            a=ImageChops.logical_or(a,raster(component))
        b=raster(printed)
        assert all(0<im.getbbox()[0]<im.getbbox()[2]<1000 and 0<im.getbbox()[1]<im.getbbox()[3]<960 for im in (a,b))
        def ink(m):return m.histogram()[-1]
        dice=2*ink(ImageChops.logical_and(a,b))/(ink(a)+ink(b))
        table.append([rid,base['page'],u(addr),cm[addr],font.getGlyphID(cm[addr]),adv,
                      ' '.join(f'{s}@{x},{y},{k}' for s,x,y,k in recipe),f'{dice:.5f}'])
    scores=[float(r[-1]) for r in table]
    print('Input forms',len(scores),'locations, mean',round(sum(scores)/len(scores),5),
          'min',min(scores),'at',table[scores.index(min(scores))][0])
    assert len(set(r[2] for r in table))==64 and set(r[4] for r in table)==set(range(2940,3004))
    assert min(scores)>.97,[r for r in table if float(r[-1])<=.97]
    tsv('input-forms','reading_id page added_code glyph glyph_id advance components_sid@x,y,scale dice_500',table)

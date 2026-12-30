"""Extend existing lookups without discarding the upstream GSUB, GPOS or GDEF."""
import unicodedata as ud
from fontTools.ttLib.tables import otTables as ot
from fontTools.otlLib import builder as b
from fontTools.pens.boundsPen import BoundsPen
from plan import ABBREV
from components import CONSONANT_FORMS

def feature(table,tag,lookups):
    # Insert feature in alphabetic order and keep all original script indices valid.
    indices=[]
    for lookup in lookups:
        indices.append(len(table.LookupList.Lookup))
        table.LookupList.Lookup.append(lookup)
    table.LookupList.LookupCount=len(table.LookupList.Lookup)
    fs=table.FeatureList.FeatureRecord
    old=list(fs)
    fr=next((v for v in fs if v.FeatureTag==tag),None)
    if not fr:
        fr=ot.FeatureRecord();fr.FeatureTag=tag
        fr.Feature=ot.Feature();fr.Feature.FeatureParams=None;fr.Feature.LookupListIndex=[]
        fs.append(fr);fs.sort(key=lambda f:f.FeatureTag)
        table.FeatureList.FeatureCount=len(fs)
    fr.Feature.LookupListIndex.extend(indices)
    fr.Feature.LookupCount=len(fr.Feature.LookupListIndex)
    for sc in table.ScriptList.ScriptRecord:
        for lang in [sc.Script.DefaultLangSys]+[l.LangSys for l in sc.Script.LangSysRecord]:
            if lang is None:continue
            ids=[fs.index(old[i]) for i in lang.FeatureIndex]
            if lang.ReqFeatureIndex!=65535:lang.ReqFeatureIndex=fs.index(old[lang.ReqFeatureIndex])
            lang.FeatureIndex=sorted(set(ids+[fs.index(fr)]))
            lang.FeatureCount=len(lang.FeatureIndex)
def bounds(gs,n):
    pen=BoundsPen(gs);gs[n].draw(pen)
    if pen.bounds:return tuple(round(v) for v in pen.bounds)
    return (0,0,0,0)
def anchor(x,y):
    return b.buildAnchor(round(x),round(y))
def layout(f,cm,plan):
    ids=f.getReverseGlyphMap()
    gs=f.getGlyphSet()
    bb={g:bounds(gs,g) for g in gs}
    classes=f['GDEF'].table.GlyphClassDef.classDefs
    pos=f['GPOS'].table;sub=f['GSUB'].table
    orig=pos.LookupList.Lookup[2].SubTable[0]
    marks={n:(r.Class,r.MarkAnchor) for n,r in zip(orig.MarkCoverage.glyphs,orig.MarkArray.MarkRecord) if classes.get(n)==3}
    bases={n:{i:a for i,a in enumerate(r.BaseAnchor) if a} for n,r in zip(orig.BaseCoverage.glyphs,orig.BaseArray.BaseRecord)}
    for cp,n in cm.items():
        if cp<32:continue
        if (0x300<=cp<=0x36f or 0x1dc4<=cp<=0x1dc9) and cp not in (0x361,0x35c):
            classes[n]=3
            if n not in marks:
                x0,y0,x1,y1=bb[n]
                cl=3 if cp in (0x334,0x335) else 2 if y1<=30 or cp==0x359 else 1
                y={1:578,2:-184,3:(y0+y1)/2}[cl]
                if cp==0x359:y=10
                marks[n]=(4,anchor(0,0)) if cp==0x31a else (cl,anchor((x0+x1)/2,y))
        else:classes.setdefault(n,1)
    # The two tie marks are positioned over a boundary. Never centre on one base.
    for c in [0x361,0x35c]:classes[cm[c]]=3
    for n in list(classes):
        if n not in bb or n in marks or classes[n]==3 or n in ('.notdef','null','space'):continue
        x0,y0,x1,y1=bb[n]; w=f['hmtx'][n][0]
        if w<=0:continue
        x=round((x0+x1+w)/4)
        aa=bases.setdefault(n,{})
        aa.setdefault(1,anchor(x,max(578,y1+160)))
        aa.setdefault(2,anchor(x,min(-184,y0-167)))
        aa[3]=anchor(x,201)
        aa[4]=anchor(x1+54,max(0,y1-705))
    pos.LookupList.Lookup[2].SubTable=[b.buildMarkBasePosSubtable(marks,bases,ids)]
    feature(pos,'mark',[])
    # Mark-on-mark attachment, with independent above/below classes.
    mm=b.MarkMarkPosBuilder(f,None)
    for n,(cl,a) in marks.items():
        if cl not in (1,2):continue
        mc='top' if cl==1 else 'bottom'
        mm.marks[n]=(mc,a)
        x0,y0,x1,y1=bb[n]
        mm.baseMarks[n]={mc:anchor(a.XCoordinate,y1+155 if cl==1 else y0-152)}
    feature(pos,'mkmk',[mm.build()])
    def seq(text):return tuple(cm[ord(c)] for c in text)
    # Preserve i and j in plain text. Suppress the dot only before above marks.
    # Leave j + ring to the original liga lookup, which has a dotless-j variant.
    single=b.buildLookup([b.buildSingleSubstSubtable({cm[105]:cm[0x131],cm[106]:cm[0x237]})])
    single_index=len(sub.LookupList.Lookup)
    ch=ot.ChainContextSubst();ch.Format=3;ch.BacktrackCoverage=[];ch.BacktrackGlyphCount=0
    ch.InputCoverage=[b.buildCoverage([cm[105],cm[106]],ids)];ch.InputGlyphCount=1
    ch.LookAheadCoverage=[b.buildCoverage([n for n,(k,_) in marks.items() if k==1],ids)]
    ch.LookAheadGlyphCount=1
    rec=ot.SubstLookupRecord();rec.SequenceIndex=0;rec.LookupListIndex=single_index
    ch.SubstLookupRecord=[rec];ch.SubstCount=1
    sub.LookupList.Lookup.append(single)
    feature(sub,'ccmp',[b.buildLookup([ch])])
    lig={seq('p͡f'):cm[0xe304],seq('ɡ͡ɣ'):cm[0xe323],seq('ɡ͡ʁ'):cm[0xe327]}
    feature(sub,'liga',[b.buildLookup([b.buildLigatureSubstSubtable(lig)])])
    alt={seq(text):cm[plan.rows[sid]['cp']] for sid,text in ABBREV.items()}
    feature(sub,'dlig',[b.buildLookup([b.buildLigatureSubstSubtable(alt)])])
    # Book-specific variants are opt-in. A1 places the breve above the turned i.
    half={(cm[plan.vowels[base][0]],cm[0x32e]):cm[plan.rows[sid]['cp']]
          for sid,base in plan.half_bases.items()}
    assert len(half)==30
    feature(sub,'ss01',[b.buildLookup([b.buildLigatureSubstSubtable(half)])])
    phones={seq(text):cm[plan.rows[sid]['cp']] for sid,text in CONSONANT_FORMS.items()}
    assert len(phones)==len(CONSONANT_FORMS)
    feature(sub,'ss02',[b.buildLookup([b.buildLigatureSubstSubtable(phones)])])
    from stop_draw import SEMIS
    dotted={cm[plan.rows[s]['cp']]:cm[plan.rows[t]['cp']] for s,t in SEMIS.items()}
    assert len(dotted)==len(set(dotted.values()))==15 and not (dotted.keys() & set(dotted.values()))
    feature(sub,'ss03',[b.buildLookup([b.buildSingleSubstSubtable(dotted)])])
    # The italic type used for alphabetic examples in §7.32. This is a
    # limited stylistic set, not a global mapping from a letter to a sound.
    from scope_parts import ITALIC
    italic={cm[ord(ch)]:cm[plan.rows[s]['cp']] for ch,s in ITALIC.items()}
    assert len(set(italic.values()))==len(italic)==26
    feature(sub,'ss04',[b.buildLookup([b.buildSingleSubstSubtable(italic)])])
    # In §7.40, the right-hand examples use ordinary Greek and Cyrillic
    # letters even when their default outlines are used in transcription.
    from contrast_draw import ALTERNATES
    right={cm[ord(ch)]:cm[plan.rows[s]['cp']] for s,ch in ALTERNATES.items()}
    assert len(right)==7 and not right.keys() & set(right.values())
    feature(sub,'ss05',[b.buildLookup([b.buildSingleSubstSubtable(right)])])
    from input_plan import install_features
    install_features(plan,cm,sub,feature)
    from print_map import install_features as install_print_features
    install_print_features(plan,cm,sub,feature)
    # 40 adjacent length marks on FIRST 64 and MAIN 89/161/176/186.
    # The median distance between origins is 246 units, versus 180 plain.
    pairs={seq(pair):(b.buildValue({'XAdvance':delta}),None) for pair,delta in
           [('AV',-52),('VA',-48),('TA',-42),('To',-42),('Te',-32),('Yo',-38),('Wa',-26),('ːː',66)]}
    feature(pos,'kern',[b.buildLookup([b.buildPairPosGlyphsSubtable(pairs,ids)])])
    return dict(base_anchors=len(bases),mark_glyphs=len(marks),stackable=len(mm.marks),new_pairs=len(pairs))

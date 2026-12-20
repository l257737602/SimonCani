"""New joins, terminals and counters for the consonant series, in 1000 upem.
These are editorial drawings. Indices are into the original 001 SFD, never
the PDF outlines. Font changes must be checked against the original plates.
"""
from match import Recorder

# Original OTF base + the arch in 001. The first narrow form has its own width.
ARCHES={1944:(839,0xe35f,235),2016:(747,0xe3d4,135),2017:(798,0xe3d5,204)}
DRAWN={1782:328,1783:411,1784:450,1806:426,1837:530,1946:792,1947:570,
       1948:792,1949:570,1950:792,1978:615,1979:813,2128:491}

def move(x,y):return ('m',(x,y))
def line(x,y):return ('l',(x,y))
def curve(*pts):
    assert len(pts)==6
    return ('c',pts)
def shift(ops,dx,dy=0):
    return [(op,tuple(a+(dy if i%2 else dx) for i,a in enumerate(v))) for op,v in ops]

def draw_phone(sid,donors,p):
    def strokes(index):
        return donors['NameMe.'+str(index)][1]
    def arch(dx,dy=0):return shift(strokes(13600)[:10],dx,dy)
    if sid in ARCHES:
        width,base,dx=ARCHES[sid]
        gs=p.otf.getGlyphSet();pen=Recorder(gs,1)
        gs[p.cm[base]].draw(pen)
        return width,pen.ops+arch(dx)
    if sid==1782:
        # The arch is fused to the right shoulder of s.
        a=strokes(24965)
        ops=a[10:18]+[curve(208,407,235,392,244,407),
            curve(258,496,234,552,162,552)]+a[6:10]+[
            curve(252,607,298,549,290,434),
            curve(287,389,282,346,281,309)]+a[20:]
    elif sid==1783:
        a=strokes(25004)
        ops=a[10:43]+[curve(34,328,36,409,46,477),
            curve(58,566,109,607,200,607)]+a[1:8]+[
            curve(68,393,82,393,142,393)]
    elif sid==1784:
        # The returning arch replaces the upper right arm of x.
        a=strokes(24935)
        ops=a[10:25]+[curve(267,299,328,391,333,463),
             curve(339,580,199,619,65,541),curve(49,531,33,546,51,565),
             curve(194,663,396,607,411,459),curve(419,377,316,284,257,221),
             curve(252,215,252,210,257,201)]+a[40:]
    elif sid==1806:
        # Reuse the crossed descender on the free-standing grooved symbol.
        a=strokes(19026);b=strokes(22156)
        ops=a[:12]+shift(b[22:43],-363)+a[25:63]+shift(b[75:84],-363)
    elif sid==1837:
        a=strokes(12900)
        ops=a[:1]+[line(356,526),curve(356,619,315,678,227,678),
             curve(170,678,170,647,165,605),curve(154,572,96,580,96,624),
             curve(96,680,162,712,236,712),curve(366,712,430,641,430,533)]+a[10:]
        ops=shift(ops,2)
    elif sid in (1946,1948,1950):
        # Link the bowl to the sloping entry stroke. Preserve the inner counter.
        loop=sid==1946
        a=strokes(22156 if loop else 23017)
        ops=a[:10]+[curve(456,393,486,393,526,393),
            curve(555,476,584,518,639,506),curve(663,500,653,489,637,479),
            curve(612,454,595,423,580,393)]+a[11:(50 if loop else 42)]+[
            line(655,365),line(566,365),
            curve(516,254,518,230,424,228)]+a[55 if loop else 47:]+[
            move(424,259),curve(476,259,482,287,514,365),
            line(466,365),curve(435,365,424,350,424,322),line(424,259)]
        if sid==1950:ops+=arch(213,4)
    elif sid in (1947,1949):
        # The small loop belongs to the ascender. The over-rounded form
        # uses a shorter lower terminal to clear the second arch.
        a=strokes(23952);b=strokes(26538);base=strokes(22384)
        ops=a[:25]+[curve(350,551,272,575,254,687),
            curve(249,718,274,732,285,700),curve(305,649,319,631,354,603),
            curve(364,683,407,718,463,718),curve(522,718,560,668,560,611),
            curve(560,543,502,500,410,518),line(416,481)]+a[38:41]+(
            a[41:55]+[curve(451,-61,432,0,418,47)] if sid==1947 else b[45:59])+base[56:]+[
            move(411,610),curve(411,540,510,534,510,610),
            curve(510,682,411,685,411,610)]
        if sid==1949:ops+=b[59:]
    elif sid in (1978,1979):
        a=strokes(24923 if sid==1978 else 25234)
        x=384 if sid==1978 else 592
        terminal=[line(x-7,711),curve(x-8,727,x-3,734,x+12,729),
            curve(x+54,706,x+100,686,x+151,669),
            curve(x+158,664,x+158,655,x+153,649),line(x+121,647),
            curve(x+81,645,x+74,638,x+74,601)]
        ops=a[:1]+terminal+a[9:] if sid==1978 else a[:27]+terminal+a[35:83]
    elif sid==2128:
        a=strokes(18754)
        ops=[move(96,732),curve(163,732,193,677,217,594)]+shift(a[5:38],14)+[
             curve(74,520,3,577,5,636),curve(6,694,43,732,96,732),move(46,638),
             curve(46,565,149,563,149,638),curve(149,711,46,716,46,638)]
    else:raise KeyError(sid)
    return DRAWN[sid],ops

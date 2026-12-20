"""MAIN, local transcriptions and print forms reviewed for 0.180.

The reading ID is a reference to a checked location, never a character code.
Coordinates are thousandths of the base em, measured from the base origin.
Word-ready addresses are append-only and independent of PDF font encodings.
"""
from dataclasses import dataclass

# Base, high breve x/y, triangle x/y, second breve x/y, dots x/y.
# The two sets of ten rows have DIFFERENT print order in the PDF streams.
VOWELS=[
 (275, -37,  0, 13,   0,-24,  0,-73,  -2),
 (346,  30,  0, 97,   0, 34,  0, 18,  -4),
 (595, -37,  0, 22,-225,-15,200,-51, 710),
 (344,  30, -8, 63,   0, 25,  0, -8,  -6),
 (547, -20,217, 22,   0,-19,217,-65,   2),
 (269,  30,  0, 63,   0, 25,  0,  2,  -2),
 (375, 230,  0,261,   0,255,  0,198,  -6),
 (382,  63,  0, 97,   0, 65,  0, 16, -11),
 (1432,222,  0,284,   0,225,  0,210,   4),
 (1434, 55,  0, 95,   0, 55,  0, 21,   6),
 (770,  63,  0,109,-212, 51,  0, 26,-212),
 (1436, 88,  0,113,   0, 70,  0, 54, -12),
 (156,  63,  0,159, -54, 77,192, 44, 713),
 (554,  72,  0,105,   0, 79,  0, 54, -12),
 (566,  80,  0,113,   0, 88,  0, 55, -12),
 (961,  84,  0,105,   0, 81,  0, 47,   5),
 (370,  95,  0,186,   0, 80,183, 42, 713),
 (479, 107,  0,136,   0,107,  0, 63,  -4),
 (127, 114,  0,149,   0, 90,  0, 71, -12),
 (351,  82,  0,124,   0, 79,  0, 47, -12),
]
UPPER={6838,6898,6922}
SYLLABIC=[(2248,229),(2297,294),(2298,224),(2301,325),(2620,221),
          (2629,356),(2251,117),(2638,214),(2646,468)]
# Keep separate origins for the compressed chart and the text. The fourth
# of each set is identical. The last sign has three pieces, not two.
BARS={267:(920,462),269:(921,462),271:(922,249),273:(923,249),275:(924,224),
      292:(920,456),295:(921,465),298:(922,252),301:(923,249),304:(924,264)}
CONTOURS=['平升降','升降平','降升平','平降升','平升降升','降升降平','升降升平','平降升降','降升降升','升降升降']
SMALL={7368:(460,750,190),7384:(436,750,190),7757:(271,800,259),
       7758:(271,800,259),7769:(271,800,259),7770:(271,800,259)}
SUBS={7201:(271,549,-250,0x2090),7203:(287,589,-275,0x2097)}
# Only for these examples, not a general substitution for the IPA inventory.
LETTERS={287:'l',597:'ɾ',388:'ŋ',347:'ç',759:'ʒ',799:'ɲ',659:'ɴ',614:'ʀ',481:'ɫ'}
NASALS={616:'n\u0329',618:'m\u0329'}

# Each specification is (address, components). A component is a project
# shape, x, y and scale. No PDF outline is used to draw these forms.
def recipes():
    data={}
    for j,(base,bx,by,tx,ty,cx,cy,dx,dy) in enumerate(VOWELS):
        rid=6825+j*6
        mark=2693 if base==275 else 830
        body=(base,0,0,1000)
        data[rid]=(0xf1000+2*j,[body,(mark,bx,by,1000),(755,tx,ty,1000)])
        data[rid+1]=(0xf1001+2*j,[body,(mark,cx,cy,1000),(866,dx,dy,1200)])
        assert (dy>500)==(rid+1 in UPPER)
    for j,(base,x) in enumerate(SYLLABIC):
        data[7037+2*j]=(0xf1028+j,[(base,0,0,1000),(845,x,0,1150)])
    data[8037]=(0xf1031,[(397,0,0,1000),(401,468,0,1000)])
    for (rid,(s,x)),n in zip(BARS.items(),[0,1,2,3,4,5,6,7,3,8],strict=True):
        mid=[(925,x,0,1000)] if s==924 else []
        data[rid]=(0xf1032+n,[(s,0,0,1000)]+mid+[(910,x*(1+len(mid)),0,1000)])
    for rid,(s,k,y) in SMALL.items():
        data[rid]=(0xf103b+{460:0,436:1,271:2}[s],[(s,0,y,k)])
    for rid,(s,x,y,addr) in SUBS.items():
        data[rid]=(addr,[(280,0,0,1000),(s,x,y,700)])
    return data

FORMS=recipes()
assert len(FORMS)==68 and len(set(a for a,_ in FORMS.values()))==64

def transform(ops,x,y,k):
    return [(op,tuple(round(val*k/1000+(x if j%2==0 else y)) for j,val in enumerate(v)))
            for op,v in ops]

def join_bar(contours):
    """Join the printed strokes into a single contour for even-odd renderers.

    The four corners of each stroke are taken from the project master. Each
    sloping stroke spans the left side of the stem. In the narrow chart the
    two strokes that form a roof overlap, leaving two small corners exposed.
    """
    strokes=[]
    for op,v in contours:
        if op=='m':strokes.append([])
        else:assert op=='l'
        if not strokes[-1] or v!=strokes[-1][0]:strokes[-1].append(v)
    assert len(strokes) in (2,3) and all(len(a)==4 for a in strokes)
    stem=strokes.pop()
    x0,x1=min(x for x,y in stem),max(x for x,y in stem)
    bottom,top=min(y for x,y in stem),max(y for x,y in stem)
    def corners(a):
        left,right=sorted(a)[:2],sorted(a)[2:]
        return (sorted(left,key=lambda q:q[1]),sorted(right,key=lambda q:q[1]))
    def cut(seg,x):
        (x1,y1),(x2,y2)=seg
        assert x1<=x<=x2
        return (x,round(y1+(x-x1)*(y2-y1)/(x2-x1)))
    left,right=corners(strokes[0])
    roof=[];floor=[]
    if len(strokes)==2:
        start,end=corners(strokes[1])
        x,y=start[1];u,v=right[1]
        assert y==v and x<=u
        if x==u:
            roof=[right[1]]
            floor=[right[0]]
        else:
            mid=(x+u)/2
            roof=[cut((left[1],right[1]),x),start[1],cut((start[1],end[1]),mid),
                  right[1],cut((start[1],end[1]),u)]
            floor=[cut((left[0],right[0]),mid)]
    else:start,end=left,right
    join_top=cut((start[1],end[1]),x0)
    join_bottom=cut((start[0],end[0]),x0)
    assert bottom<=join_bottom[1]<join_top[1]<=top
    points=left+roof+[join_top,(x0,top),(x1,top),(x1,bottom),(x0,bottom),join_bottom]+floor
    return [('m' if j==0 else 'l',point) for j,point in enumerate(points)]

def draw_forms(p,cm,cs,add):
    from match import Recorder
    # Offsets of ink in the project master relative to the printed side
    # bearings. In particular, combining marks have zero advance but their
    # outlines need not be centred at the PDF origin.
    adjust={866:(-115,0),845:(-205,0),566:(9,0)}
    done={}
    for rid,(cp,parts) in FORMS.items():
        if cp in done:
            assert parts==done[cp]
            continue
        done[cp]=parts
        advance=p.shapes[parts[0][0]]['width']
        if rid in SUBS:
            # The preceding p remains an ordinary, separately editable p.
            s,x,y,k=parts[-1]
            parts=[(s,x-advance,y,k)]
        if rid in BARS or rid in SMALL or rid in SUBS or rid==8037:
            s,x,y,k=parts[-1]
            advance=x+p.shapes[s]['width']*k/1000
        contours=[]
        for sid,x,y,k in parts:
            pen=Recorder(None,1)
            cs[cm[p.rows[sid]['cp']]].draw(pen)
            dx,dy=adjust.get(sid,(0,0))
            contours.extend(transform(pen.ops,x+dx*k/1000,y+dy*k/1000,k))
        if rid in BARS:contours=join_bar(contours)
        add(cp,advance,contours)

def typed(p,rid):
    cp,parts=FORMS[rid]
    base=chr(p.rows[parts[0][0]]['cp'])
    if rid in SUBS:return 'p'+chr(cp),''
    if rid in SMALL:return base,'ss08=1'
    if rid in BARS:return chr(cp),''
    if rid==8037:return base+' '+chr(p.rows[401]['cp']),'ss06=1'
    if rid>=7037:return base+'\u0329','ss06=1'
    if rid in UPPER:second='\u0308'
    elif parts[-1][0]==866:second='\u0324'
    else:second=chr(p.rows[755]['cp'])
    return base+second+'\u0306','ss06=1'

def install_features(p,cm,sub,feature):
    from fontTools.otlLib import builder as b
    import unicodedata as ud
    def names(s):return tuple(cm[ord(c)] for c in s)
    def ligatures(mapping):
        return b.buildLookup([b.buildLigatureSubstSubtable(mapping)])
    def singles(mapping):
        return b.buildLookup([b.buildSingleSubstSubtable(mapping)])
    stacked={};small={}
    for rid,(cp,_) in FORMS.items():
        seq,style=typed(p,rid)
        if style=='ss06=1':
            # Some shaping engines recompose a base with one mark first.
            variants={seq,ud.normalize('NFC',seq)}
            if seq[0]=='i':variants.add('ı'+seq[1:])
            for s in variants:
                if all(ord(c) in cm for c in s):
                    assert len(s)>=2
                    stacked[names(s)]=cm[cp]
        if style=='ss08=1':small[cm[ord(seq)]]=cm[cp]
    feature(sub,'ss06',[ligatures(stacked)])
    feature(sub,'ss07',[
        singles({cm[ord(c)]:cm[p.rows[s]['cp']] for s,c in LETTERS.items()}),
        ligatures({names(c):cm[p.rows[s]['cp']] for s,c in NASALS.items()})])
    feature(sub,'ss08',[singles(small)])


# Search keys for the examples, transcribed from the surrounding prose.
# These labels are never used to generate the actual phonetic string.
WORDS={
 2774:'man',2776:'inferior / emphasis',2778:'entry',2780:'doña',2782:'song',2784:'Dehnung',
 2799:'beep',2802:'tender',2805:'keg',2816:'qiiq',2818:'train',2819:'dry',2822:'síť',
 2823:'podíl',2829:'sa”aal',2832:'five',2835:'the thing',2838:'size',
 2841:'dilution（英）',2842:'dilution（美）',2843:'delusion（英）',2844:'delusion（美）',
 2853:'shū',2854:'rén（台湾）',2855:'rén（普通话）',2858:'chéri',2859:'géiso',
 2874:'jefe（美洲）',2875:'pegar',2878:'jefe（伊比利亚）',2879:'Ring',2893:'fariħ',
 2899:'fune',2900:'lobo',2901:'fa“aaliiya-h',2909:'hit',2910:'behind',
 2917:'umhlaba',2918:'indlala',2919:'Llanelli',2935:'wad',2944:'yes',2945:'wet',
 2946:'nuit',2947:'kawari',2949:'Asua 语例',2951:'re',2953:'rein',2954:'recht',
 2956:'caro（西）',2957:'caro（意）',2958:'caro（葡）',2959:'carro（西）',2960:'carro（意）',
 2963:'carro（葡）',2964:'carro（巴西）',2973:'red（英）',2974:'red（美）',
 2978:'lily',2980:'Karl',2982:'paglia',2983:'olla',2986:'Bill',2989:'lo’',
 3037:'Halley',3038:'Harry',3039:'long',3040:'wrong',3041:'wall',3042:'war',
 3048:'mal',3049:'mar',3050:'alma',3051:'arma',3052:'male',3053:'mare',
 3054:'alto',3055:'arto',3057:'per parlare',
}
EXERCISES={i:'发音练习 '+str(i-2998) for i in range(2999,3012)}
EXTRA={2961,2962,2990,2991,2993,2994,3017}
AFFRICATES=set(range(2264,2280))|set(range(2282,2286))|set(range(2328,2344))
OFFIPA=set(range(637,642))|{643,644,664,666,667,668,669,670,686}
BOXES=set(range(1534,1543))
CURVES=set(range(319,329))
MANDARIN=set(range(7025,7033))
SELECTED=(set(FORMS)|set(WORDS)|set(EXERCISES)|EXTRA|AFFRICATES|OFFIPA|BOXES|CURVES|MANDARIN)
assert len(WORDS)==79 and len(SELECTED)==244

@dataclass(frozen=True)
class Input:
    text:str
    feature:str
    word:str
    mode:str
    label:str
    note:str

def decide(p,rid,ids,label,note):
    """Return an editable spelling and a no-feature print spelling."""
    def shape(s):return chr(p.rows[s]['cp'])
    assert rid in SELECTED
    if rid in FORMS:
        cp,strokes=FORMS[rid]
        assert sorted(s for s,x,y,k in strokes)==sorted(ids)
        text,style=typed(p,rid)
        direct='p'+chr(cp) if rid in SUBS else chr(cp)
        if rid in BARS:
            mode='调符图形'
            note='保留调线与竖线的相对位置。仅记录形状，不指定数值调高。'
            if rid in (273,301):
                note+='图 7.1 标 Low falling，§7.28 作 low rising。两处印形相同。'
            if rid in (275,304):note+='两段间距在图 7.1 为 224，正文为 264，单位是千分之一 em。'
        elif rid in SMALL:
            mode='字号与基线'
            s,k,y=SMALL[rid]
            note=f'按原图把 {text} 缩至 {k/10:g}%，相对同行正文或括号抬高 {y/1000:g} em。只对该字启用 ss08。'
        elif rid in SUBS:
            mode='独立下标'
            s,x,y,c=SUBS[rid]
            note=f'保留正常 p，接下标字母 U+{c:04X}。下标高为原字号的 70%，基线下移 {-y/1000:g} em。'
        elif rid==8037:
            mode='带留白的图形'
            note='两个边框之间的空白表示正常音域。输入时中间用一个空格，ss06 将空隙排为 0.15 em。'
        elif rid>=7037:
            mode='成音节附标'
            note='先输入喉音，再加 U+0329。按该例放大下竖线至 115%，保留各自的横向位置。'
        else:
            mode='元音叠印'
            if rid in UPPER:
                info='双点在上，短音符在双点上方'
                label=label.replace('上下附标','上方两层附标')
            elif strokes[-1][0]==755:info='空心三角在下，用项目部件 U+F02F3'
            else:info='双点在下，采用 U+0324'
            note=f'底字在先，{info}，最后输入 U+0306。'
            if strokes[0][0]==275:note+='保留 i 的点，短音符另行抬高。'
        return Input(text,style,direct,mode,label,note)
    if rid in BOXES:
        assert ids==[1481+rid-1534]
        return Input(shape(ids[0]),'',shape(ids[0]),'方格图示',label,'按叉号在方格内的位置取图示原形码。这里只表示相对位置。')
    if rid in CURVES:
        assert ids==[1133+rid-319]
        label=label.split(' · ')[0]+' · '+CONTOURS[rid-319]
        return Input(shape(ids[0]),'',shape(ids[0]),'调线图形',label,'按 o 上方线条从左至右标记走向。图例不指定调值。')
    if rid in OFFIPA:
        s,=ids
        mode='省略号' if rid<=641 else '表中音标' if rid in (664,666) else '表中异形'
        note={'省略号':'此格实印省略号，使用 U+2026，不补入假定音标。',
              '表中音标':'按位置保留该格的印形。周围的其他音标另行记录。',
              '表中异形':'原表采用专门的异体。保留该格字样，不能直接据此替换其他位置的字母。'}[mode]
        return Input(shape(s),'',shape(s),mode,label,note)
    if rid in MANDARIN:
        mode='送气对照'
    elif rid in AFFRICATES:
        mode='塞擦音对照'
        assert len(ids)==2
        if rid<=2271:assert ids[0]==ids[1]
        if rid>=2282:note='原文列作反例。保留两个独立字形，不插入连结附标。'
    elif rid in WORDS:
        mode='例词转写'
        label=WORDS[rid]
        note='按该词的原页转写保留音段、重音和长度。'
        if rid in (2841,2910,3038):note+='短横用于省写，保留在转写中。'
        if rid==2842:
            assert ids==[629,269,166,268,287,288,127,356,269,270]
            ids=ids[:2]+ids[3:]
            note='原页序号 2361 为排版断行。连续转写去掉这一笔，原页与坐标复排保留行末短横。'
        if rid in (2959,2960):note+='注意西班牙语的轻击在前，意大利语的轻击在后。'
    else:
        assert rid in EXERCISES or rid in EXTRA
        mode='练习与对照'
        label=EXERCISES.get(rid,label)
        note='保留原例的音段顺序、重复次数和长音记号。'
    transcribe={**LETTERS,**NASALS}
    def spell(replacements):
        return ''.join(replacements.get(s,shape(s))+(' ' if s in (206,249) else '') for s in ids)
    word=spell({})
    text=spell(transcribe)
    style='ss07=1' if word!=text else ''
    return Input(text,style,word,mode,label,note)

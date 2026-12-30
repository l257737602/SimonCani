"""Explicit spellings of 0.180's 434 outside forms. Keys are ink IDs.
No lookup uses the extracted character, a font name or an Adobe glyph name.
"""
from scope_parts import ORIGINAL_OUTSIDE,SLICES,ITALIC

def ordered(ids,text):
    assert len(ids)==len(text)
    return dict(zip(ids,text,strict=True))

COVER={
 **ordered(list(range(15))+[16],'NaturlPhoneics&T'),
 **ordered(range(17,32),'Articulaoy,d&Fn'),
 **ordered(range(32,53),'LucianoCeprUvstyfV,Il'),
 **ordered(range(53,68),'207(pdD.8)LICOM'),
 **ordered(range(68,89),'Nihlno–qupes,mbvadtr.'),
}

# Compositions with several letters remain strings. In particular the
# first letter of Wi does not stand for a copyright sign.
ROMAN={124:'r',126:'l',131:'a',134:'c',135:'i',139:'Th',140:'f',148:'&',157:'7',
       167:'R',170:'V',172:'C',175:'S',208:'N',210:'L',216:'j',229:'q',260:'[',
       293:'Wh',299:'Wi',320:'Fi',322:'Fl',324:'Vi',325:'J',433:'‹',434:'›',
       683:'K',1501:'Fl',3156:'Ti'}
SLANTED={94:'F',141:'N',142:'P',143:'T',145:'H',178:'I',179:'A',198:'L',230:'U',
         250:')',253:'E',284:'.',291:'&',292:'(',298:'M',300:'W',301:'5',302:'1',
         307:'S',329:'(',330:'D',334:'Th',354:'[',355:']',362:'.',389:'fi',427:'–',
         428:'V',429:'C',430:'O',431:'2',432:'ffi',435:'ff',482:';',484:'fl',
         562:'R',569:'Wh',575:')',604:'G',624:'B',628:'?',636:'S',647:'d',678:'3',
         699:'J',794:'ß',795:'Ö',811:'Q',978:'Z',1429:'&',1490:'!',1492:'î',
         2921:'Y',2923:'Fi',3103:'ç',3154:'Ti'}
SMALLCAPS={92:'V',93:'I',**ordered(range(217,229),'NATURLPHOECS'),
           256:'D',257:'M',264:'F',265:'W',266:'X',296:'B',297:'K',363:'G',499:'Y',
           500:'Z',674:'TH',731:'J',792:'Q'}
BOLD={**ordered(range(189,195),'Contes'),**ordered(range(238,244),'0.Frwd'),
      316:'b',317:'l',338:'1',339:'P',340:'u',**ordered(range(357,362),'Tacip'),
      415:'Th',416:'f',424:'&',**ordered(range(450,456),'Ovhmgy'),497:'2',498:'D',
      561:'fi',609:'ff',682:'4',789:'6',790:'A',791:'V',806:'M',807:'S',814:'I',
      824:'7',825:'ffi',1037:'Q',1038:'k',1358:'’',1373:'‹',1374:'L',1375:'›',1376:'x',
      1377:'!',1425:'z',1625:',',1626:'B',2819:'E',2820:'j'}
BOOK={**ordered([*range(100,106),*range(107,117)],'NaturlPhoneics&T'),
      117:'A',118:'y',119:',',120:'d',121:'f',254:'s',318:'b',826:'I'}
HEADING={417:'N',418:'P',419:'T',420:'/',421:'H',422:'h',425:'r',
         **ordered(range(1359,1373),'AtlaneLiguscoI')}
ALT={966:'I',967:'P',968:'A',1623:'L',1627:'E',1628:'L',2919:'l',2920:'i'}

GREEK={462:'ν',463:'ό',464:'μ',465:'ο',466:'ς',468:'κ',469:'α',470:'ώ',
       472:'δ',473:'ῆ',474:'λ',676:'ὀ',677:'ρ',696:'ί',697:'ι',700:'Λ',972:'ύ',
       973:'ά',974:'γ',990:'ζ',991:'έ',992:'σ',993:'τ',1383:'ε',1384:'ω',
       2138:'χ',2139:'ᾢ',2140:'ρ',2141:'ι',2142:'γ',2143:'ε',2144:'ο',
       3111:'ξ',3112:'π',3113:'ῥ',3114:'/',3115:'-',3116:'β',3117:'υ',
       3119:'φ',3120:'ψ',3124:'θ',3129:'ᾳ',3130:'ῃ',3131:'ῳ',3132:'ᾱ',
       3133:'ζ',3135:'Α',3136:'ᾆ',3137:'ἶ',3139:'ᾴ',3140:'ῄ',3141:'ῷ',
       3142:'ὄ',3143:'ϊ',3144:'ϋ',3145:'ἀ',3146:'ΐ',3147:'ἱ',3148:'ή',
       3149:'ῖ',3150:'ἷ'}
CYR={687:'н',688:'е',689:'т',1493:'в',1494:'о',1495:'д',1496:'к',1497:'а',
     2931:'П',2932:'р',2945:'ж',2946:'ь',2947:'с'}
# FIRST 30. Each column is a distinct design, with the same twelve letters.
DEMO=[
   ordered([501,516,517,518,391,519,507,520,521,512,522,523],'faldogpytmrw'),
   ordered([524,502,508,525,392,506,526,527,511,528,529,515],'faldogpytmrw'),
   ordered([530,509,504,505,393,531,532,533,534,535,514,536],'faldogpytmrw'),
   ordered([537,538,503,539,394,540,541,510,542,543,513,544],'faldogpytmrw')]
NAMES=['Manoj','Carol','Colto','Frida']
STYLES=[('封面',COVER),('正文',ROMAN),('斜体',SLANTED),('小型大写',SMALLCAPS),('粗体',BOLD),
        ('书名',BOOK),('标题',HEADING),('标题异体',ALT),('希腊文',GREEK),('西里尔文',CYR),
        *zip(NAMES,DEMO),('花饰',{1587:''})]
TEXT={s:txt for _,members in STYLES for s,txt in members.items()}
ROLE={s:key for key,members in STYLES for s in members}
ALL=set(TEXT)-set(COVER)
assert set(TEXT)==ORIGINAL_OUTSIDE-SLICES.keys(),(ORIGINAL_OUTSIDE-SLICES.keys()-TEXT.keys(),TEXT.keys()-ORIGINAL_OUTSIDE)
assert sum(len(g) for n,g in STYLES)==len(TEXT)==434 and len(ALL)==346

# Only add a standard spelling if the previous font does not already
# provide it. The alternate drawing of a shared letter is always opt-in.
UPRIGHT={2138,2139,2140,2141,2142,2143,2144,3133}
PREVIOUS=set('αβγδηθιλμσφχк/-')
PUBLIC={s:c for s,c in (GREEK|CYR).items()
        if c not in PREVIOUS and (s not in UPRIGHT or s==2139)}
PUBLIC.update({795:'Ö',1492:'î'})
assert len(PUBLIC)==len(set(PUBLIC.values()))
EXTRA_CAPITAL='Ἆ'
ALIAS={1006:'ы',3151:'ἵ'}
# The ordinal of the stylistic set is a document-level convention.
# Provide a no-feature spelling whenever the same character occurs twice.
STYLES_BY_TAG={
    'ss09': {s:c for s,c in (GREEK|CYR).items() if s not in UPRIGHT}|{695:'η',996:'χ'},
    'ss10': {s:GREEK[s] for s in UPRIGHT}|{1503:'σ'},
    **{f'ss{i}':group for i,group in enumerate(DEMO,11)},
    'ss15': {s:c for s,c in ROMAN.items() if s!=322},
    'ss16': {s:c for s,c in SLANTED.items() if s not in (329,575,636,362,647,1429)}|
            {s:c for c,s in ITALIC.items()},
    'ss17': SMALLCAPS, 'ss18': BOLD,
    'ss19': {s:c for s,c in BOOK.items() if s not in (254,826)},
    'ss20': HEADING|{322:'Fl'},
}
# A variant without a second standard spelling is safe only by address.
def slot(s):
    if s in COVER:return None
    return ord(PUBLIC[s]) if s in PUBLIC else 0xf0000+s

def tag_for(s):
    if s in COVER or s in PUBLIC or s==1587:return ''
    return next((tag for tag,d in STYLES_BY_TAG.items() if s in d),'')

def install_features(p,cm,sub,feature):
    from fontTools.otlLib import builder as b
    for tag,mapping in STYLES_BY_TAG.items():
        singles={};joins={}
        for sid,word in mapping.items():
            output=cm[p.rows[sid]['cp']]
            names=tuple(cm[ord(c)] for c in word)
            if len(names)==1:
                if names[0]==output:continue
                assert names[0] not in singles,(tag,sid,word)
                singles[names[0]]=output
            else:
                assert names not in joins
                joins[names]=output
        lookups=[]
        if joins:lookups.append(b.buildLookup([b.buildLigatureSubstSubtable(joins)]))
        if singles:lookups.append(b.buildLookup([b.buildSingleSubstSubtable(singles)]))
        assert lookups
        feature(sub,tag,lookups)

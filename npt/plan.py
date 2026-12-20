"""Binding decisions for these four byte-identical editions. IDs are NOT Unicode."""
from scope_parts import SLICES as SCOPE, PUBLIC, ORIGINAL_OUTSIDE
from scope_draw import source as scope_source
import print_map,print_draw
from finish_draw import WIDTHS as FINISH_WIDTHS, origin as finish_origin
from components import RECIPES, VOWEL_RECIPES
from appendix_draw import WIDTHS as APPENDIX_WIDTHS
from phonic_draw import WIDTHS as PHONIC_WIDTHS, DRAWN as PHONIC_DRAWN, EXTRA_CELLS, BRACKETS
from sign_draw import WIDTHS as SIGN_WIDTHS, DRAWN as SIGN_DRAWN
from series_draw import WIDTHS as SERIES_WIDTHS
from stop_draw import WIDTHS as STOP_WIDTHS,BODIES
from phone_draw import ARCHES,DRAWN
from collections import defaultdict, Counter
from fontTools.ttLib import TTFont
from scan import ROOT, OUT, WORK, read, sha, PDFS

BOOK_HASHES=[
 '826958e8e79ace3d96cc16aaa8f52192b7ce41973ad4dc288aa98aa3464138e5',
 '085da4f47126df40997557b7edae2ec68eccdb3b1cf557e7e9ec2dd6e348e3c2',
 'be2a80c8bd603b9f598dba0f3ee1cfcb54251242311921193fcd37fdc8541da7',
 '84ec2cb41162529d7acd5187290da83e368c8bcac6eaffa8888535bb3365841f']
def check_books():
    if [sha(p.read_bytes()) for p in PDFS]!=BOOK_HASHES:
        raise ValueError('Different PDFs. Recheck chart locations before reusing these IDs.')
    if sha((ROOT/'SimonCani.otf').read_bytes())!='f28331beb0941b7ef88e16f79f56b67de929005428fbd2727c189f44d91a37bb':
        raise ValueError('Expected unmodified upstream e7e6e68.')
def chapter(d,p):
    if d==0:return '00-06'
    if d in (2,3):return '22'
    return str(max(c for c,first in [(7,1),(8,31),(9,68),(10,91),(11,146),(12,168),(13,194),(14,218)] if p>=first)).zfill(2)
def pool(r):return r['font'].split('+')[-1]
def u(c):return 'U+%04X'%c if c is not None else ''
# Independently read positions on MAIN PDF p. 2, Fig. 7.1, and the supporting text.
# The same sign can have a different *meaning* elsewhere. These are input options.
STANDARD={
 'A':169,'B':246,'D':158,'E':215,'F':196,'G':159,'H':180,'I':176,'M':174,
 'O':150,'P':123,'Q':182,'T':130,'U':319,'W':255,'Y':327,'Z':384,'g':155,
 '‹':200,'›':201,'↘':797,'↗':798,'ɽ':477,'ʟ':658,'β':662,'χ':939,
 'ɮ':932,'ɭ':938,'ʘ':942,'ǀ':943,'ǃ':944,'ǂ':945,'ǁ':946,
 'ɓ':947,'ɗ':948,'ʄ':949,'ɠ':950,'ʛ':951,'ʼ':952,'ʍ':953,'ʜ':954,'ʡ':956,
 'ɧ':958,'ʰ':839,'˞':848,'ʷ':869,'ˠ':871,'ˤ':872,'ˡ':896,
 'ƕ':1002,'ʅ':1051,'ʠ':1086,'ʱ':1092,'ɚ':1101,'−':1036,
 'ʺ':1115,'ʹ':1117,'ˉ':1118,'ˇ':1123,'ˆ':1125,'ƹ':2589,
 'ă':831,'ë':860,'ö':861,'ó':905,'ō':906,'ò':907,'ő':904,'ȍ':908,
 'ǒ':915,'ô':916,'ñ':1390,'ü':2136,'ĕ':1112,
 '\u0306':830,'\u0339':840,'\u031c':841,'\u031f':842,'\u033d':846,
 '\u032f':847,'\u033c':868,'\u032a':892,'\u033a':893,'\u033b':894,
 '\u203f':834,
 'ɟ':929,'ʃ':930,'ʝ':935,'ɣ':936,'ʋ':937,'ʕ':941,'ɺ':957,'ɤ':962,
 'ʲ':870,'ⁿ':895,
 '\u0325':837,'\u032c':838,'\u0320':843,'\u0308':844,'\u0329':845,
 '\u0324':866,'\u0330':867,'\u0303':873,'\u031e':874,'\u031d':875,
 '\u0318':876,'\u0319':877,
}
# These are text alternatives in the particular context of Fig. 7.1, NOT
# Unicode identities of outline IDs. Keep the printed alternate accessible.
IPA_TEXT={
 849:'u\u0325',850:'t\u032c',851:'s\u032c',852:'ɔ\u0339',853:'o\u0339',
 854:'ɔ\u031c',855:'o\u031c',856:'u\u031f',857:'o\u031f',858:'e\u0320',859:'i\u0320',
 862:'e\u033d',863:'o\u033d',864:'e\u032f',865:'o\u032f',
 878:'b\u0324',879:'b\u0330',880:'a\u0330',881:'t\u033c',882:'d\u033c',883:'t\u0334',
 884:'e\u031e',885:'x\u031e',886:'e\u031d',887:'w\u031d',888:'e\u0318',889:'o\u0318',
 890:'e\u0319',891:'o\u0319',898:'t\u032a',899:'d\u032a',900:'t\u033a',901:'d\u033a',
 902:'t\u033b',903:'d\u033b',917:'o\u1dc4',918:'o\u1dc5',
 959:'k\u0361p',960:'t\u035cs',
}
LEVELS={909:'˥',911:'˦',912:'˧',913:'˨',914:'˩'}
# Fig. 8.10, middle block. The same triples recur in 8.21.
HALF_ROWS=((1455,1512,565,1456,1518),(1457,1458,1513,772,1517),
           (1507,1459,1460,773,1516),(1508,1511,1461,1462,1515),
           (1509,1463,1514,1464,1520),(1465,1466,1510,1467,1519))
HALF={f'{chr(65+i)}{j}':s for i,row in enumerate(HALF_ROWS) for j,s in enumerate(row)}
# Optical centres in the 1000-unit cell. Only OT outlines are used in these forms.
BREVE_CENTRES={1518:393,1457:136,1517:323,1507:208,1516:226,1508:236,
               1515:215,1509:212,1463:256,1465:290,1466:241}
# Only in MAIN p.2, left level tick plus vertical stem = one tone letter.
TONE_ROWS=[
 (395,2956,2980,2960,413,409,2940,2941,2828,2983,2964,2963,2984),
 (2967,2965,2966,1130,2808,2969,749,818,2972,2973,2971,2970),
 (611,1124,2968,2976,2974,2975,2978,2977)]
TONE_SLOTS={sid:f'{i}.{j}' for i,row in enumerate(TONE_ROWS,1) for j,sid in enumerate(row,1)}
# Preserve the text for editorial abbreviations, also make their printed forms
# accessible via discretionary ligatures. Do not shorten genuine prose globally.
ABBREV={333:'Ch',490:'fig',258:'cf',295:'ie'}
# High-confidence legacy addresses, grouped by shape and tone function.
LEGACY={2907:0xe8f6,2910:0xe8f7,2908:0xe8f8,2909:0xe8f9,
        1122:0xe8fb,2915:0xe904,2916:0xe905,2911:0xe906,2913:0xe907,
        2917:0xe909,2912:0xe90a,2914:0xe90b,2968:0xe90e,2976:0xe90f,
        2974:0xe910,2975:0xe911,2978:0xe912,2977:0xe913,
        611:0xe90c,1124:0xe90d,2808:0xe914,2969:0xe915,749:0xe916,
        818:0xe917,2972:0xe918,2973:0xe919,2971:0xe91a,2970:0xe91b}
def drawn(sid):
    return sid in (815,816,817,819,965,1124,1130,1379,1575,2304,2321,2327,2415,2416,2560,2808) or 2965<=sid<=2978
def span(a,b):return set(range(a,b+1))
# Reference-only shapes selected from the rendered plates and phonetic runs.
# General italic prose, historical scripts in examples, furniture and Latin
# capitals used as chapter headings do not define the phonetic repertoire.
SPECIAL=(span(837,964)|span(996,1036)|span(1042,1164)|span(1431,1469)|
         span(1502,1586)|span(1588,1622)|span(1629,2135)|span(2148,2788)|
         span(2795,2818)|span(2825,2918)|span(2924,2930)|span(2933,2944)|
         span(2948,3059)|span(3073,3096)|{441,442,445,446,458,545,546,547,548,
          549,550,551,552,555,556,557,558,559,560,563,564,565,570,571,572,573,
          574,603,605,606,607,610,612,613,615,616,617,618,619,620,621,622,623,
          627,630,631,632,633,634,655,658,669,672,673,679,681,691,692,695,707,
          708,709,710,711,712,713,714,715,716,720,721,722,723,727,728,729,
          730,742,746,747,748,749,750,751,752,753,754,755,756,757,758,759,
          760,761,762,763,764,765,766,767,768,769,771,772,773,774,775,776,
          777,778,779,780,781,782,783,785,787,788,797,798,799,815,816,817,
          818,819,820,821,822,823,828,829,830,831,832,833,834,965,969,970,
          975,976,980,985,3151,3152,3153,3157,3158,3159})
# Shape IDs are pinned below by comparing a digest across *all* outlines.
class Plan:
    def __init__(self):
        check_books()
        self.books=read(WORK/'books.json')
        assert [x['sha256'] for x in self.books]==BOOK_HASHES
        self.src=read(WORK/'sources.json')
        self.shapes=read(WORK/'shapes.json')
        self.m,self.o,self.g,self.s=[read(WORK/(f+'.json')) for f in ('phones','otf','graphs','sopho')]
        self.by=defaultdict(list)
        for r in self.src:self.by[r['sid']].append(r)
        self.hash=sha(''.join(s['sha256'] for s in self.shapes).encode())
        if self.hash!='83a0406d227347bf02ce80085208de810ce7ba91683d8e472a1fb633dcd38a7b':
            raise ValueError('Printed shape IDs have changed. Revalidate the plan.')
        assert len(self.shapes)==3160
        self.otf=TTFont(ROOT/'SimonCani.otf')
        self.cm=self.otf.getBestCmap()
        self.rev={n:c for c,n in self.cm.items()}
        self.sc=TTFont(ROOT/'sophonetica.ttf').getBestCmap()
        self.srev={n:c for c,n in self.sc.items()}
        self.core={sid:ord(k) for k,sid in STANDARD.items()}
        self.core.update(LEGACY)
        # 22A, PDF p.2, seq 3287, uses an en dash in the chapter range.
        # All 22 source slots for the same ink also identify it as endash.
        assert len(self.by[244])==22 and sum(r['count'] for r in self.by[244])==755
        assert all((r['name'],r['raw'])==('endash','–') for r in self.by[244])
        self.core[244]=0x2013
        self.core[965]=0x2c71
        self.core[1379]=0x0333  # §8.11, double underline
        self.vowels={}
        chart=read(ROOT/'NPT-proof'/'SimonCani-NPT-map.json')['entries']
        lookup={(r['font'],r['code']):r for r in self.src if r['doc']==1}
        for ref in chart:
            r=lookup[ref['pdf_font'],int(ref['pdf_code'],16)]
            sid=r['sid'];c=ord(ref['target'])
            if ref['figure']=='8.3':
                assert self.cm[c]==ref['otf_glyph']
                self.vowels[sid]=(c,ref['slot'])
            else:
                assert self.core[sid]==c and self.m[sid][0][0]==ref['sfd001_candidate']
        assert len(self.vowels)==60
        self.slots={slot:sid for sid,(_,slot) in self.vowels.items()}
        self.half_bases={sid:self.slots[slot] for slot,sid in HALF.items()}
        self.used=set(self.cm)|set(self.core.values())
        self.rows=[]
        for sid,sh in enumerate(self.shapes):
            rlist=self.by[sid]
            family={pool(r) for r in rlist}
            scoped=sid in BRACKETS or sid in SPECIAL or any(x.startswith(('Apizz','Giobarby','AiutoBold','AxyzBold','AlibiBold','AdhocBold','AbileBold','AgensBold','AdhocAdhoc','AcinaBold','AtedBold','AngloBold')) for x in family)
            nn,score,width=self.m[sid][0]
            oname,os,ow=self.o[sid][0]
            sn,ss,sw=self.s[sid][0]
            sc=self.srev.get(sn)
            donor=score>=.995 and abs(width-sh['width'])<=1 and sh['ops']
            origin='001' if donor else ''
            if not donor and self.g[sid][0][1]>=.995 and abs(self.g[sid][0][2]-sh['width'])<=1 and sh['ops']:
                origin='002'
            cp=None;label='outside';text='';source=''
            if not sh['ops']:
                cp=32;label='space';source='OTF'
            elif sid in self.vowels:
                cp,slot=self.vowels[sid];label='8.3-'+slot;source='OTF'
            elif sid in self.core:
                cp=self.core[sid];label='standard' if cp<0xe000 else 'legacy-tone'
                if cp in self.cm:source='OTF'
                elif drawn(sid) or sid in (838,843):source='draw'
                else:source=origin or 'PDF'
            elif sid in ABBREV:
                cp=0xf0000+sid;text=ABBREV[sid];label='editorial';source=origin
            elif os>=.994 and oname in self.rev and abs(ow-sh['width'])<=2 and self.rev[oname]>0:
                cp=self.rev[oname];label='upstream-shape';source='OTF'
            elif sid in EXTRA_CELLS:
                assert not scoped
                cp=0xf0000+sid;label='visual-only'
            elif scoped:
                # Do not project a Sophonetica name onto another shape. Require
                # independent matching outlines, metrics and a clear runner-up gap.
                if (sc and 0xe000<=sc<0xe8c0 and sc not in self.used
                    and ss>=.995 and self.s[sid][1][1]<ss-.01 and sw==sh['width']
                    and donor and sn.startswith('can')):
                    cp=sc;label='legacy-candidate'
                else:
                    cp=0xf0000+sid;label='visual-only'
                if drawn(sid):source='draw'
                elif not origin and score>=.997:source='001-width'
                elif os>=.995 and ow==sh['width'] and oname not in self.rev:
                    source='OTF-unencoded'
                else:source=origin or 'PDF'
            if sid in ARCHES or sid in DRAWN:
                assert source=='PDF' and cp==0xf0000+sid
                source='OTF+001' if sid in ARCHES else '001-redrawn'
            if sid in RECIPES or sid in VOWEL_RECIPES:
                recipes=VOWEL_RECIPES if sid in VOWEL_RECIPES else RECIPES
                assert source=='PDF' and cp==0xf0000+sid and sh['width']==recipes[sid][0]
                source='001-composed'
                if sid==1476:
                    text='y\u0307'
            if sid in APPENDIX_WIDTHS:
                assert source=='PDF' and cp==0xf0000+sid and sh['width']==APPENDIX_WIDTHS[sid]
                source='appendix-drawn' if sid==2748 else '001-appendix'
            if sid in BRACKETS:
                assert source=='002' and cp==0xf0000+sid and sh['width']==BRACKETS[sid]
            if sid in FINISH_WIDTHS:
                assert source=='PDF' and cp==0xf0000+sid and sh['width']==FINISH_WIDTHS[sid]
                source=finish_origin(sid)
            if sid in PHONIC_WIDTHS:
                assert source==('' if sid in EXTRA_CELLS else 'PDF')
                assert cp==0xf0000+sid and sh['width']==PHONIC_WIDTHS[sid]
                source='phonic-drawn' if sid in PHONIC_DRAWN else '001-phonic'
            if sid in SIGN_WIDTHS:
                assert source=='PDF' and cp==0xf0000+sid and sh['width']==SIGN_WIDTHS[sid]
                source='sign-drawn' if sid in SIGN_DRAWN else '001-sign'
            if sid in SERIES_WIDTHS:
                assert source=='PDF' and cp==0xf0000+sid and sh['width']==SERIES_WIDTHS[sid]
                source='001-series' if sid!=2556 else 'series-drawn'
            if sid in STOP_WIDTHS:
                assert source=='PDF' and cp==0xf0000+sid and sh['width']==STOP_WIDTHS[sid]
                source='001-parts' if sid in BODIES else '001-joins'
            if sid in BREVE_CENTRES:
                assert source=='PDF' and cp==0xf0000+sid
                source='OTF-composed'
            if sid in ORIGINAL_OUTSIDE:
                assert cp is None and label=='outside'
            if sid in SCOPE:
                assert sid in ORIGINAL_OUTSIDE and sh['width']==SCOPE[sid][0]
                cp=ord(PUBLIC[sid]) if sid in PUBLIC else 0xf0000+sid
                assert cp not in self.used
                label='standard' if sid in PUBLIC else 'visual-only'
                source=scope_source(sid)
            if sid in print_map.ALL:
                assert sid in ORIGINAL_OUTSIDE and sh['width']==print_draw.WIDTHS[sid]
                cp=print_map.slot(sid)
                assert cp not in self.used
                source=print_draw.origin(sid)
                label='standard' if sid in print_map.PUBLIC else 'print-variant'
            if sid in print_map.TEXT:text=print_map.TEXT[sid]
            if sid in IPA_TEXT:text=IPA_TEXT[sid]
            if cp is not None:self.used.add(cp)
            self.rows.append(dict(id=sid,cp=cp,status=label,source=source,text=text))

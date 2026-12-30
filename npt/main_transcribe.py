"""Read MAIN from ink IDs and page coordinates. Never use PDF copy strings."""
from collections import Counter
from contextlib import closing
from dataclasses import dataclass, field
from itertools import count
import re
import sqlite3

from transcribe import (Line, SPELL, DEMO, SPACE, WORK, PDFS, BOOK_HASHES,
                        read, sha, full)
from main_forms import group_size, address, ALIASES
import main_ten as ten
import main_tail as tail

BASE = WORK / 'NPT-Main'
LAST = 227
CHAPTERS = [(1,'第 7 章'), (31,'第 8 章'), (62,'第 8 章附录'), (68,'第 9 章'),
            (91,'第 10 章'), (92,'图 10.1 辅音总表'), (96,'10.2 鼻音'), (101,'10.3 塞音'),
            (105,'10.4 塞擦音'), (112,'10.5 擦音'), (118,'10.6 近音'), (125,'10.7 颤音等'),
            (128,'10.8 边音'), (132,'第 10 章附录')] + tail.CHAPTERS
SECTION = re.compile(r'^((?:[789]|1[0-4])(?:\.\d+){1,3})\. ')
# The numbers in the keys are PDF page and zero-based paint sequence.
TITLES = tail.TITLES | {(1,0), (31,0), (62,0), (68,0), (91,0), (132,30)}
SUBHEADS = ten.SUBHEADS | tail.SUBHEADS | {
    (1,32), (1,1075), (7,1040), (9,2174), (10,683), (13,34), (16,745),
    (18,1818), (19,34), (20,0), (20,875), (21,2081), (23,931), (25,718),
    (25,1421), (27,1261), (29,1785), (36,1972), (39,2420), (48,2782), (54,877),
    (57,443), (60,990), (62,8), (63,0), (63,264), (64,0), (64,869),
    (65,0), (66,0), (66,599), (73,0), (74,2873), (75,2802), (78,2004),
    (81,2144), (83,1873), (84,1186), (85,202), (89,0),
}
CAPTIONS = ten.CAPTIONS | tail.CAPTIONS | {
    (2,29), (13,2167), (14,1132), (16,1799), (32,2776), (33,2777),
    (35,1471), (41,266), (41,716), (42,1493), (43,370), (43,451),
    (45,20), (52,2199), (53,544), (56,2949), (59,2853), (61,2165),
    (61,2204), (62,641), (63,216), (63,503), (64,801), (64,1307),
    (65,874), (65,195), (66,550), (71,551), (71,467), (71,495),
    (72,680), (90,2247),
}
WRAPPED = ten.WRAPPED | tail.WRAPPED | {(1,15), (25,1496), (41,802), (64,1394), (23,1927),
           (90,2338), (90,2424), (90,2516), (90,2617), (90,2716), (90,2811), (90,2910)}
BLANK = tail.BLANK | {(2,62), (45,45), (65,235), (65,914), (71,617), (135,1999), (138,918)}
# Preserve the relative positions of symbols, grids and drawings. Text-only
# table 8.11 is set with Word cells, as are the four comparison lists below.
PLATES = {
    (2,63): (2476,(68,70,546,736),'7.1'),
    (13,1677): (2166,(123,289,482,595),'7.2'),
    (14,333): (1131,(77,60,535,661),'7.3'),
    (16,1288): (1798,(162,220,457,589),'7.4'),
    (32,3050): (3055,(89,128,518,179),'8.1'),
    (33,2771): (2776,(111,255,455,346),'8.2'),
    (35,2301): (2701,(54,222,531,418),'8.3'),
    (41,1711): (1735,(64,487,523,676),'8.4.1'),
    (41,1652): (1710,(83,233,485,346),'8.4.2'),
    (42,2373): (2701,(78,260,531,451),'8.5'),
    (43,1011): (1033,(67,390,517,661),'8.6'),
    (43,988): (1010,(103,178,477,355),'8.7'),
    (45,46): (160,(63,64,519,759),'8.8'),
    (52,1905): (2198,(83,63,520,352),'8.9'),
    (53,407): (543,(48,61,533,640),'8.10'),
    (59,2810): (2852,(160,62,423,172),'8.12'),
    (61,2309): (2317,(172,201,411,273),'8.13'),
    (61,2318): (2339,(120,104,458,176),'8.14'),
    (62,754): (917,(179,178,441,500),'8.15'),
    (62,723): (723,(276,116,333,151),'§8.32'),
    (63,583): (599,(85,472,500,648),'8.16'),
    (63,600): (632,(100,56,493,339),'8.17'),
    (64,1437): (1444,(116,441,498,540),'8.18'),
    (64,1445): (1445,(198,189,406,244),'8.19'),
    (64,1406): (1406,(276,115,333,149),'§8.36'),
    (65,463): (873,(105,478,485,680),'8.20'),
    (65,236): (462,(100,61,484,446),'8.21'),
    (66,2004): (2401,(101,409,514,585),'8.22'),
    (71,618): (764,(65,336,519,634),'9.1'),
    (71,765): (887,(76,235,510,300),'9.2.1'),
    (71,888): (925,(64,58,522,198),'9.2.2'),
    (72,2585): (2600,(84,462,527,603),'9.2.3'),
    (90,3024): (3052,(79,64,534,184),'9.2.4'),
}
PLATES.update(ten.PLATES)
PLATES.update(tail.PLATES)
ORDER = ten.ORDER | tail.ORDER | {'7.2':576, '8.8':739, '8.20':660}
MORE = ten.MORE | tail.MORE
# Page -> start of each column, exclusive end, and length of longest column.
TABLES = {
    23: ((1072,1351,1583), 1831, 27),
    24: ((761,1319,1857), 2392, 40),
    51: ((1104,1658), 2169, 27),
    60: ((1033,1471,1877), 2328, 27),
}
RAISED = {(49,2509), (50,871)}
SPELLING = SPELL | {
    984:'ú', 1006:'ы', 1008:'ì', 1010:'¿', 1011:'H', 1012:'?', 1039:'c', 1040:'a',
    1041:'n', 1042:'~', 1070:'9', 1071:'8', 1072:':', 1170:'*',
    1426:'I', 1427:'P', 1428:'A', 1568:'o', 1600:'U', 1639:'N', 2083:'fl',
    2685:'Fl', 2759:'‘', 2762:'E', 2763:'7', 3043:'–', 3055:'q',
}
# In §9.27 keep the printed Greek shapes, including the unusual omega.
# The tentative spellings from script-examples.tsv are search aids only.
GREEK = {**{s:SPELL[s] for s in range(2138,2145)},1503:'σ'}
# Search aliases do not replace contrasting outlines in the DOCX.
SEARCH = DEMO | {287:'l', 347:'ç', 388:'ŋ', 481:'ɫ', 597:'ɾ', 614:'ʀ', 640:'ı',
                 659:'ɴ', 759:'ʒ', 799:'ɲ', 835:'eg', 969:'\u035c', 971:'ý', 977:'ṇ',
                 979:'ƀ', 983:'ƒ', 998:'š', 999:'ʿ', 1220:'ž', 1256:'œ', 1262:'û',
                 1443:'1', **{1444+i:str(i) for i in range(10)},
                 2145:'hl', 2146:'Ll', 2147:'ll', 2756:'Ch'}
LIGATURES = {72:'fi',80:'fl',89:'ff',99:'ffi',109:'ffl'}


@dataclass
class MainLine(Line):
    cell: tuple = ()
    forms: dict = field(default_factory=dict)
    combinations: dict = field(default_factory=dict)

    @property
    def y(self):
        if not self.figure:
            return self.items[0]['y']
        _, rect, number = PLATES[self.figure]
        return ORDER.get(number,rect[3])

    @property
    def mark(self):
        return 'MAIN_%s_%s' % self.key

    @property
    def spans(self):
        if not self.items:
            return ()
        if self.figure in MORE:
            return ((self.key[1],PLATES[self.key][0]),MORE[self.key])
        return ((self.items[0]['seq'],self.items[-1]['seq']),)

    @property
    def reading(self):
        def expand(s,t):
            if s < -tail.SUBSCRIPT:
                s = -s-tail.SUBSCRIPT
            if self.page>=146 and s in (350,403,404):
                return SPELLING[s]
            if self.key==(158,1133) and s==1392:
                return 'X'
            if 91<=self.page<=145 and s in ten.DIGITS:
                return ten.DIGITS[s]
            if len(t)==1 and ord(t) in self.forms:
                return self.forms[ord(t)][1]
            if t in ('ﬁ','ﬂ','ﬀ','ﬃ','ﬄ'):
                return SPELL.get(s,'ffl')
            if self.page==86 and s in GREEK:
                return GREEK[s]
            if s in self.combinations and len(t)==1:
                return self.combinations[s]
            return SEARCH.get(s,t) if t==chr(0xf0000+s) else t
        text = ''.join(expand(s,t) for s,t in self.parts)
        if self.key in tail.REFERENCES:
            text += ' | fig '+tail.REFERENCES[self.key]
        return text


def cells(page,lines):
    tail.cells(page,lines)
    if page == 56:
        # Fig. 8.11 has two header lines and six rows of measurements.
        grid = [l for l in lines if 2607<=l.key[1]<2949]
        ys = sorted({round(l.y) for l in grid},reverse=True)
        assert len(ys)==8 and len(grid)==47
        for line in grid:
            line.cell = ys.index(round(line.y)), sum(line.items[0]['x']>x
                                                      for x in (166,235,310,375,447))
    if page in TABLES:
        starts,end,height = TABLES[page]
        for i,start in enumerate(starts):
            stop = (starts+(end,))[i+1]
            column = [l for l in lines if start<=l.key[1]<stop]
            assert len(column)==(24 if page==60 and i==2 else height)
            for j,line in enumerate(column):
                line.cell = j,i


def collect(db,page):
    rr = list(db.execute('SELECT seq,x,y,em,rotated,sid,cp,subset FROM evidence '
                         'WHERE doc=1 AND page=? ORDER BY seq', (page,)))
    assert rr and [r['seq'] for r in rr]==list(range(len(rr)))
    lines, figures, labels = [], [], set()
    for key,(end,_,_) in PLATES.items():
        if key[0] == page:
            plate = MainLine(page,[] if end is None else rr[key[1]:end+1],role='plate',figure=key)
            if key in MORE:
                a,b = MORE[key]
                plate.items.extend(rr[a:b+1])
            figures.append(plate)
            labels.update(r['seq'] for r in plate.items)
    # Chapter 10 has raised beta, h, vowel forms and hyphens up to 2.65 pt
    # above the baseline. Consecutive text lines are at least 12 pt apart.
    tolerance = 2.7 if page>=91 and page!=171 else .05
    for r in rr:
        if r['seq'] in labels:
            continue
        assert not r['rotated'], (page,dict(r))
        # The raised s and n are embedded in a word on the surrounding line.
        if (page,r['seq']) not in RAISED | {(12,3145),(12,3146)} and (
                not lines or abs(r['y']-lines[-1].items[0]['y'])>tolerance):
            lines.append(MainLine(page,[]))
        lines[-1].items.append(r)
    cells(page,lines)
    return sorted(lines+figures,key=lambda l:-l.y)


def tone_forms(db):
    # §7.28. The five level bars have IPA code points. The five contours
    # use previously checked, joined NPT outlines. Keep all source IDs.
    groups = {}
    for a,b,c in db.execute("SELECT paint_seq,shape_ids,input_codes FROM readings "
                            "WHERE doc=1 AND page=20 AND shape_ids LIKE '% 910'"):
        seq, shapes = tuple(map(int,a.split())), tuple(map(int,b.split()))
        assert seq==tuple(range(seq[0],seq[-1]+1)) and len(seq)==len(shapes)
        groups[seq[0]] = shapes,chr(int(c.removeprefix('U+'),16))
    assert len(groups)==10
    return groups


def spelling(codes):
    return ''.join(chr(int(c.removeprefix('U+'),16)) for c in codes.split())


def contoid_combinations(db):
    # Only use reviewed base + mark spellings in the chapter that defines
    # them. They are search aliases. The printed glyphs stay in the runs.
    aliases = {}
    for sid,codes in db.execute(
            "SELECT shape_ids,input_codes FROM readings WHERE doc=1 "
            "AND page BETWEEN 68 AND 90 AND kind='附标组合'"):
        text = spelling(codes)
        earlier = aliases.setdefault(int(sid),text)
        assert len(text)==2 and earlier==text
    assert len(aliases)==46
    return aliases


def decode(line,widths,tones,serial=None):
    prev = None
    skip = 0
    tab = ten.item_tab(line) or tail.category_tab(line)
    stacks = ten.stacks(line)
    for i,r in enumerate(line.items):
        if skip:
            skip -= 1
            if not stacks:
                prev = r
            continue
        s,n = r['sid'],r['seq']
        size,j = stacks.get(i,(None,i))
        origin = line.items[j]
        if prev is not None:
            a = prev['sid']
            gap = (origin['x']-prev['x']) / prev['em'] - widths[a]
            if i==tab:
                line.parts.append((0,'\t'))
                line.note('tab',r)
            elif line.figure and (gap>1. or gap<-.7 or abs(prev['y']-r['y'])>2):
                line.parts.append((0,' | '))
            elif (gap>.15 and a not in SPACE and s not in SPACE
                  and (line.figure or not ten.kern_only(line.page,a,s))
                  and not (line.page==60 and s==314) and (line.page,n)!=(86,3096)):
                line.parts.append((0,' '))
                line.note('space',r)
        t = SPELLING.get(s,chr(r['cp']))
        if line.page>=146 and s in (350,403,404):
            # Use NPT's slashed zero and paired delimiters. A fallback
            # math font may omit them or give them unrelated proportions.
            t = chr(r['cp'])
        if (line.page,n) in ten.L_IN_PROSE or (line.page,n) in tail.L_IN_PROSE:
            assert s==287
            t='l'
        if s==2756:
            assert (line.page,n)==(137,474)
            line.note('reference-review',r)
        if line.page==86 and s in GREEK:
            assert 3072<=n<=3075 or 3094<=n<=3097
            t = chr(r['cp'])
            if n in (3072,3094):
                line.note('greek-review',r)
        length = 0 if line.figure else group_size(line.page,line.items,i)
        if size:
            group = line.items[i:i+size]
            code = next(serial)
            assert 0x100000<=code<0x10fffe
            # Reading starts with the base, including when painted last.
            parts = []
            seen = set()
            for u in [origin]+[v for v in group if v is not origin]:
                if ten.position(u) in seen:
                    line.note('repeat-mark',u)
                    continue
                seen.add(ten.position(u))
                sid = u['sid']
                parts.append(ALIASES.get(sid,SEARCH.get(sid,SPELLING.get(sid,chr(u['cp'])))))
            line.forms[code] = group,''.join(parts)
            t = chr(code)
            skip = size-1
            line.note('spacing-mark' if size==1 else 'stack',r)
        elif length:
            code = address(line.page,n)
            group = line.items[i:i+length]
            reading = ''.join(ALIASES.get(u['sid'],SPELLING.get(u['sid'],chr(u['cp'])))
                              for u in group)
            line.forms[code] = group,reading
            t = chr(code)
            skip = length-1
            line.note('spacing-mark' if length==1 else 'stack',r)
        # Overprinted twice at one position, 0.21 pt above the baseline.
        if (line.page,n)==(12,3145):
            nxt = line.items[i+1]
            assert s==nxt['sid']==458 and r['x']==nxt['x'] and r['y']==nxt['y']
            skip = 1
            line.note('double-ink',r)
        if line.page==20 and n in tones:
            shapes,t = tones[n]
            assert tuple(u['sid'] for u in line.items[i:i+len(shapes)])==shapes
            skip = len(shapes)-1
            line.note('tone',r)
        if line.page==28 and n in LIGATURES:
            assert SPELLING.get(s,'ffl')==LIGATURES[n]
            t = chr(r['cp'])
            line.note('letter-example',r)
        if line.page>=146 and not line.figure and r['y']-line.y < -1 and r['em']<11:
            assert line.page in (147,148)
            s = -tail.SUBSCRIPT-s
            line.note('lowered',r)
        elif ((line.page,n) in RAISED or (91<=line.page<=145 and not line.figure and r['y']-line.y>2)
              or (line.page>=146 and not line.figure and r['em']<11)):
            s = -s
            line.note('raised',r)
        if t==' ' and (not line.parts or line.parts[-1][1]==' '):
            line.note('trim',r)
        else:
            line.parts.append((s,t))
        if size==0:
            mark = line.items[i+1]
            line.parts.append((mark['sid'],chr(mark['cp'])))
            skip = 1
        prev = origin
    assert skip==0
    if line.parts and line.parts[-1][1]==' ':
        line.note('trim',prev)
        line.parts.pop()
    if line.key in ten.OPEN_BRACKETS:
        line.note('brackets-as-printed',line.items[0])
    if line.key in tail.REFERENCES:
        line.note('figure-as-printed',line.items[0])


def classify(l,margin):
    if l.figure:
        return 'plate'
    if l.y>765:
        return 'header'
    if l.key in BLANK or (l.cell and not l.text):
        assert not l.text
        return 'blank'
    if l.cell:
        return 'cell'
    if l.key in CAPTIONS:
        return 'caption'
    if l.key in TITLES:
        return 'title'
    if l.key in tail.SUBTITLES or l.page==168:
        return 'update'
    if l.key in SUBHEADS:
        return 'subhead'
    if l.key in WRAPPED:
        return 'wrap'
    if l.key in {(31,18),(91,30)}:
        return 'update'
    if l.key==(23,1831):
        return 'note'
    if SECTION.match(l.text):
        return 'section'
    if '\t' in l.text:
        return 'item'
    if l.items[0]['x']>margin+7:
        return 'paragraph'
    return 'continue'


def join(prior,l):
    last = prior.items[-1]
    if prior.text.endswith('-'):
        prior.note('join-hyphen',last)
        prior.parts.pop()
    else:
        l.parts.insert(0,(0,' '))
        l.note('join-space',l.items[0])
    l.role = 'continue'


def transcribe():
    assert sha(PDFS[1].read_bytes())==BOOK_HASHES[1]==read(WORK/'books.json')[1]['sha256']
    widths = [s['width']/1000 for s in read(WORK/'shapes.json')]
    paras,headers = [],[]
    prose = None
    with closing(sqlite3.connect((WORK/'pages.sqlite').as_uri()+'?mode=ro',uri=True)) as db:
        db.row_factory = sqlite3.Row
        tones = tone_forms(db)
        aliases = contoid_combinations(db)
        for page in range(1,LAST+1):
            lines = collect(db,page)
            # Natural Tonetics starts a fresh sequence of recto/verso pages.
            margin = 70 if (page+int(page>=168))%2 else 83
            serial = count(0x100000+1024*(page-96))
            for l in lines:
                if 68<=page<=90:
                    l.combinations = aliases
                decode(l,widths,tones,serial)
                l.role = classify(l,margin)
                if l.role in ('header','blank'):
                    headers.append(l)
                    continue
                # A plate or table may sit in the middle of a sentence. Keep
                # its source location, finish the paragraph first in Word.
                if l.role in ('continue','wrap'):
                    dest = paras[-1] if l.role=='wrap' else prose
                    assert dest is not None, (l.key,l.text)
                    join(dest[-1],l)
                    dest.append(l)
                    continue
                paras.append([l])
                if l.role in ('paragraph','section'):
                    prose = paras[-1]
                if l.role in ('subhead','title','update'):
                    prose = None
            painted = Counter(r['seq'] for l in lines for r in l.items)
            assert painted==Counter(range(len(painted)))
    return paras,headers


if __name__=='__main__':
    paras,headers = transcribe()
    print(Counter(p[0].role for p in paras),len(headers),'headers/blanks')

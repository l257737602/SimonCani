"""Transcribe FIRST in reading order. Keep the book text in work/."""
import re
import sqlite3
from collections import Counter
from contextlib import closing
from dataclasses import dataclass, field

import print_map as pm
from plan import ABBREV, BOOK_HASHES
from scan import WORK, PDFS, read, sha

LAST = 90
BASE = WORK / 'NPT-First'
SUPER = {184:'o', 185:'ff', 186:'c', 187:'a', 188:'n', 207:'ff', 331:'i'}
# Keys identify the printed shapes. The PDF copy values are never input.
SPELL = {
    **pm.TEXT, **{sid:c for c,sid in pm.ITALIC.items()}, **SUPER, **ABBREV,
    106:' ', 144:'/', 160:'fi', 162:'ff', 177:'ffi', 181:'?', 209:'fl',
    251:',', 267:'/', 277:'ʤ', 294:'’', 306:'ù', 308:'C', 309:'[', 314:']',
    328:'%', 332:'à', 335:'&c', 337:':', 348:'f', 349:'i', 350:'∅', 386:',',
    403:'⟨', 404:'⟩', 406:'f', 407:'ū', 411:'ọ', 412:'ọ̀', 414:'ọ́',
    423:'(', 426:')', 440:'vs', 458:'͡', 459:'ʧ', 467:'ó', 471:'ô', 475:'ê',
    483:'&/or', 485:'i̯', 486:'u̯', 487:'ĭ', 488:'ŭ', 489:'é', 560:'G', 606:'°',
    673:'3', 675:'ō',
    684:'T', 685:'ñ', 686:'ħ', 693:'ē', 694:'í', 695:'η', 705:'cm', 706:'c/s',
    758:'K', 761:'R', 762:'5', 784:'ò', 793:'ü', 796:'ö', 800:'è', 805:'á',
    812:'ā', 813:'ǎ', 820:'…',
}
# The comparison typefaces in §§1.5 and 2.4 must remain visibly different even
# when a reader ignores Word's optional stylistic sets.
DEMO = {k:t for group in pm.DEMO for k,t in group.items()}
for s in DEMO:
    del SPELL[s]
# In §2.20 even the precise shape of an italic letter is being discussed.
# Synthetic italics would turn #99 and #647 into two copies of the same d.
del SPELL[647]
LETTER_EXAMPLES = {767,773,779,785,791,797,801,838,873,880,885,
                   *range(1015,1026),1107,1138,1143,1154,1185,1192,1197,1228,1271,1276}
TITLES = {(2,816), (5,0), (11,0), (27,0), (45,0), (56,0), (69,0), (73,0)}
SUBTITLES = {(12,0), (16,2581), (22,2351), (32,1994), (41,652), (44,0), (48,0),
             (60,1479), (65,697), (67,0), (73,492), (75,273), (76,1094), (77,755),
             (80,763), (84,29), (84,1990), (85,2348), (86,3123), (87,1261)}
SECTION = re.compile(r'^([0-6](?:\.\d+){1,3})\. ')
SIGN = {2094,2095,2122,2146,2169}
SPACE = {91,106}
HARD = {(26,1178), (32,669), (35,278), (37,837), (40,2002),
        (58,2641), (60,699), (74,77)}

# Text captions live outside the crops. Key is the first painted label.
# Last seq, PDF rectangle in points (left, bottom, right, top), caption locator.
# FIRST 37 is an unnumbered, spatial arrangement of vowel signs.
PLATES = {
    (33,2587): (2766,(77,72,512,178),'2.1'),
    (34,2800): (2939,(90,485,519,587),'2.2'),
    (35,2472): (2581,(121,410,458,525),'2.3'),
    (36,2151): (2509,(94,610,522,725),'2.4'),
    (36,2510): (2532,(105,207,511,320),'2.5'),
    (37,2846): (2878,(154,487,442,565),'§2.12'),
    (38,2094): (2107,(109,638,496,691),'2.6'),
    (38,2108): (2121,(126,365,488,434),'2.7'),
    (38,2122): (2126,(143,137,476,206),'2.8'),
    (39,2752): (2755,(74,108,508,208),'2.9'),
    (41,2762): (2834,(88,534,505,608),'2.10'),
    (56,2003): (2077,(121,200,490,335),'4.1'),
    (57,850): (1301,(65,443,520,718),'4.2'),
    (57,1433): (1556,(100,62,496,274),'4.3'),
    (61,1775): (1849,(66,55,515,349),'4.4'),
    (65,2683): (2692,(162,103,421,168),'4.5'),
    (71,2943): (2957,(129,134,445,232),'5.1'),
    (72,'fig5_2'): (None,(354,411,454,465),'5.2'),
    (72,'fig5_3'): (None,(277,57,531,175),'5.3'),
    (74,2601): (2626,(75,539,534,678),'6.1.1'),
    (75,1167): (1697,(85,315,495,676),'6.1.2'),
    (76,1973): (2280,(94,62,506,273.6),'6.2'),
    (77,1939): (1949,(119,392,455,445),'6.3'),
    (77,1950): (1964,(106,163,455,221),'6.4'),
    (77,1965): (1973,(71,77,511,136),'6.5'),
    (79,1734): (1740,(166,530,423,589),'6.6'),
    (79,1720): (1723,(124,371,458,428),'6.7'),
    (79,1724): (1730,(159,204,412,257),'6.8'),
    (79,1731): (1733,(126,66,451,122),'6.9'),
    (80,2498): (2502,(93,95,532,151),'6.10'),
    (81,2446): (2465,(64,545,516,604),'6.11'),
    (81,2426): (2445,(70,185,513,244),'6.12'),
    (82,3003): (3015,(141,106,459,181),'6.13'),
    (83,2375): (2381,(128,454,453,514),'6.14'),
    (83,2382): (2384,(111,157,469,216),'6.15'),
    (84,2613): (2616,(181,679,422,739),'6.16'),
    (87,2436): (2477,(262,422,486,480),'6.17'),
    (87,2511): (2566,(192,348,490,422),'6.18'),
    (88,2640): (2758,(101,306,511,377),'6.19'),
    (88,2759): (2804,(88,234,526,280),'6.20'),
    (89,2479): (2634,(116,116,475,272),'6.21'),
}
# Additional labels after the caption in paint order. The two unlettered
# illustrations on p.72 have bookmarks but no source character numbers.
EXTRA_LABELS = {(56,2003):(2115,2117), (57,850):(1343,1432),
                (57,1433):(1588,1588), (61,1775):(1927,2279)}
# Sort side-by-side figures immediately after the final line of their captions.
PLATE_ORDER = {'4.2':701, '5.2':430, '5.3':115, '6.17':448, '6.18':375}
CONTINUATIONS = {(56,24), (65,2496), (72,2573), (72,2636), (72,2660),
                 (87,2576), (87,2596)}
CAPTIONS = {(33,2552), (34,703), (35,919), (36,29), (36,1416), (38,149),
            (38,1027), (38,1736), (39,2509), (41,612), (43,3234),
            (56,2078), (57,1302), (57,1557), (61,1850), (65,2406), (71,2502),
            (72,2535), (72,2610), (74,220), (75,183), (76,2281), (77,1107),
            (77,1861), (77,1888), (79,681), (79,1007), (79,1421), (79,1641),
            (80,2442), (81,557), (81,1862), (82,2792), (83,1000), (83,1951),
            (84,0), (87,2478), (87,2567), (88,1714), (88,1766), (89,2241)}


@dataclass
class Line:
    page: int
    items: list
    parts: list = field(default_factory=list)  # (shape ID, editable spelling)
    edits: list = field(default_factory=list)
    role: str = ''
    para: int = 0
    figure: tuple = ()

    @property
    def key(self):
        return self.figure or (self.page, self.items[0]['seq'])

    @property
    def y(self):
        if self.figure:
            _, rect, number = PLATES[self.figure]
            return PLATE_ORDER.get(number, rect[3])
        return self.items[0]['y']

    @property
    def spans(self):
        if not self.items:
            return ()
        first, last = self.items[0]['seq'], self.items[-1]['seq']
        if self.key in EXTRA_LABELS:
            return ((first,PLATES[self.key][0]), EXTRA_LABELS[self.key])
        return ((first,last),)

    @property
    def mark(self):
        return 'FIRST_%s_%s' % self.key

    @property
    def text(self):
        return ''.join(t for _, t in self.parts)

    @property
    def reading(self):
        def read_part(s,t):
            if self.page == 44 and t == chr(0xf0000+s):
                return SPELL.get(s,t)
            return DEMO.get(s,t)
        return ''.join(read_part(s,t) for s,t in self.parts)

    def note(self, action, r):
        self.edits.append(f"{action}@{r['seq']}")


def collect(db, page):
    rr = list(db.execute('SELECT seq,x,y,em,rotated,sid,cp,subset FROM evidence '
                         'WHERE doc=0 AND page=? ORDER BY seq', (page,)))
    assert rr and [r['seq'] for r in rr] == list(range(len(rr)))
    lines, figures, labels = [], [], set()
    for key,(last,_,_) in PLATES.items():
        if key[0] != page:
            continue
        data = rr[key[1]:last+1] if last is not None else []
        if key in EXTRA_LABELS:
            a,b = EXTRA_LABELS[key]
            data += rr[a:b+1]
        labels.update(r['seq'] for r in data)
        figures.append(Line(page,data,role='plate',figure=key))
    for r in rr:
        if r['seq'] in labels:
            continue
        assert not r['rotated'] and 89 <= r['sid'] <= 823, (page, dict(r))
        # Baseline rounding at font switches can be up to 0.01 point.
        # Preserve paint order within lines, including overstruck marks.
        if not lines or lines[-1].role or abs(r['y'] - lines[-1].items[0]['y']) > .05:
            lines.append(Line(page, []))
        lines[-1].items.append(r)
    return sorted(lines+figures, key=lambda l:-l.y)


def spelling(r):
    return SPELL.get(r['sid'], chr(r['cp']))


def decode(line, widths):
    prev = None
    for r in line.items:
        s = r['sid']
        if prev is not None:
            a = prev['sid']
            gap = (r['x']-prev['x']) / prev['em'] - widths[a]
            if line.role == 'plate' and (gap>1. or gap<-.7 or abs(prev['y']-r['y'])>2):
                line.parts.append((0, ' | '))
            elif line.page <= 4 and line.role != 'header' and gap > 2:
                line.parts.append((0, '\t'))
                line.note('tab', r)
            elif gap > .15 and a not in SPACE and s not in SPACE:
                line.parts.append((0, ' '))
                line.note('space', r)
        t = spelling(r)
        if line.page == 44 and r['seq'] in LETTER_EXAMPLES:
            assert r['cp'] == 0xf0000+s
            t = chr(r['cp'])
            line.note('letter-example',r)
        if (line.page, r['seq']) == (23,1325):
            # An arch over ONE monogram, explicitly contrasted here with
            # the bare monogram and, on the next line, t + tie + esh.
            assert s == 459 and line.parts[-1][0] == 458
            line.parts.pop()
            t += '\u0311'
            line.note('arch-over-monogram', r)
        # In §3.2.8 two spaces separate faces, one space belongs to a face.
        if (line.page,r['seq']) == (53,1523):
            assert t == ' '
            t = '\u00a0'
            line.note('no-break',r)
        if t == ' ' and (not line.parts or line.parts[-1][1] == ' ') and line.key != (53,1505):
            line.note('trim', r)
        else:
            line.parts.append((s, t))
        prev = r
    if line.parts and line.parts[-1][1] == ' ':
        line.note('trim', prev)
        line.parts.pop()


def classify(line, margin):
    n, i = line.key
    if line.role == 'plate':
        return 'plate'
    if line.key in CONTINUATIONS:
        return ''
    if line.key in CAPTIONS:
        return 'caption'
    if n==43 and 2428<=i<3234:
        return 'notation'
    if line.key in TITLES:
        return 'title'
    if line.key in SUBTITLES:
        return 'subhead'
    if n <= 4:
        if line.key == (3,243):
            return ''
        if n == 2 and i in (15,43):
            return 'book'
        assert line.text.count('\t') == 1, (line.key,line.text)
        return 'chapter' if re.search(r'\t\d+\. ',line.text) or line.key==(2,0) else 'entry'
    if n == 10 and i in SIGN:
        return 'signature'
    if SECTION.match(line.text):
        return 'section'
    if n == 10 and i in (391,764,1001,1173,1323):
        return 'item'
    if line.items[0]['x'] > margin + 7:
        return 'paragraph'
    return ''


def transcribe():
    assert sha(PDFS[0].read_bytes()) == BOOK_HASHES[0] == read(WORK/'books.json')[0]['sha256']
    widths = [s['width']/1000 for s in read(WORK/'shapes.json')]
    paras, headers = [], []
    with closing(sqlite3.connect((WORK/'pages.sqlite').as_uri()+'?mode=ro',uri=True)) as db:
        db.row_factory = sqlite3.Row
        for page in range(2, LAST+1):
            lines = collect(db, page)
            margin = min(l.items[0]['x'] for l in lines if not l.figure and l.y < 765)
            # Figure 4.3 sits at the foot of p.57 in the middle of a sentence.
            # Finish that sentence on p.58 before inserting the caption and
            # diagram. The source index keeps the original page numbers.
            if page == 57:
                lines, deferred = lines[:-2], lines[-2:]
                assert [l.key for l in deferred] == [(57,1557),(57,1433)]
            if page == 58:
                resume = next(i for i,l in enumerate(lines) if l.key == (58,222))
                lines[resume:resume] = deferred
            for l in lines:
                if l.y > 765 or l.key == (43,3268):
                    l.role = 'blank' if l.key == (43,3268) else 'header'
                    decode(l, widths)
                    headers.append(l)
                    continue
                decode(l, widths)
                l.role = classify(l, margin)
                if l.role:
                    paras.append([])
                else:
                    prior = paras[-1][-1]
                    assert not prior.figure, (prior.key,l.key)
                    last = prior.items[-1]
                    if prior.text.endswith('-'):
                        if (prior.page,last['seq']) in HARD:
                            prior.note('keep-hyphen', last)
                            if (prior.page,last['seq']) == (32,669):
                                l.parts.insert(0,(0,' '))
                                l.note('join-space',l.items[0])
                        else:
                            prior.note('join-hyphen', last)
                            prior.parts.pop()
                    else:
                        l.parts.insert(0, (0,' '))
                        l.note('join-space', l.items[0])
                    l.role = 'continue'
                l.para = len(paras)+11
                paras[-1].append(l)
        painted = Counter((l.page,r['seq']) for l in headers + [l for p in paras for l in p]
                          for r in l.items)
        expected = Counter(tuple(r) for r in db.execute(
            'SELECT page,seq FROM evidence WHERE doc=0 AND page BETWEEN 2 AND ?', (LAST,)))
        assert painted == expected
    return paras, headers


def full(p):
    return ''.join(l.text for l in p)


if __name__ == '__main__':
    paras, headers = transcribe()
    print('FIRST 2–%s, excluding the separate cover:' % LAST,
          len(paras), 'paragraphs,', sum(map(len,paras)), 'lines/plates,',
          len(headers), 'running headers or blanks')

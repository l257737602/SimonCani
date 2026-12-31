"""Compile local Chinese samples from the verified English runs. Keep book text in work/."""
import csv
import argparse
import re
from collections import defaultdict
from dataclasses import dataclass, replace
from hashlib import sha256
from io import BytesIO
from pathlib import Path

from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import RGBColor
from docx.text.paragraph import Paragraph
from docx.enum.table import WD_TABLE_ALIGNMENT

import zh_seventh as seven
import zh_eighth as eight
import zh_ninth as nine
import zh_tenth as ten
import zh_eleventh as eleven
import zh_twelfth as twelve
import zh_thirteenth as thirteen
import zh_fourteenth as fourteen
import zh_twenty_second as twenty_two

from word_proof import start, embed, element, qn, Pt, Document
from zh_font import apply_docx
from wps_proof import WORK, WPS_FONT, WPS_NAME, PLAIN, mapping, contents

SOURCE = WORK/'zh-sample.txt'
LOCK = WORK/'zh-sample-sources.tsv'
TERMS = Path(__file__).with_name('zh-terms.tsv')
STEM = {'F':'First','M':'Main','D':'22'}
PLATES = {'M939':['M940','M941','M942'], 'D294':['D295'], 'D296':['D297','D298'], 'D299':['D300']}
GROUPS = {
    'F148':('前言','§0.1–0.4','FIRST  ·  PDF 5–6'),
    'F194':('第 1 章','§1.1–1.5','FIRST  ·  PDF 11–15'),
    'M354':('第 8 章','§8.1','MAIN  ·  PDF 31'),
    'M929':('第 10 章','§10.01、10.02、10.1','MAIN  ·  PDF 91–95'),
    'M2173':('第 12 章','§12.1','MAIN  ·  PDF 169'),
    'D294':('第 22 章','§22.68–22.70','第 22 章下卷  ·  PDF 12–13  ·  书页 476–477'),
}
NOTE = '第 22 章所述音系和分期沿用作者的分析。“早期官话”暂译自 Old Mandarin Chinese。'
INTRO = '本册选译前言及第 1、8、10、12、22 章的部分小节。例音沿用原书的 canIPA 记法，图表保留原貌。'
EXAMPLE = re.compile(r'\[[^\]]+\]|/[^/]+/|\U000f0187, \U000f0188, \U000f0189, \U000f018a')
SPECIAL = {'M933':'\U000f0868','M944':'/','M945':'[⁕°]'}
# Within the foreword and the first chapter neither / nor [ reliably opens a
# transcription. URLs, glosses, editorial insertions and abbreviations occur.
SPECIAL.update({
    'F188': r'\U000f0150',
    'F226': r'\[[^\]]+\]|⟨[^⟩]+⟩',
    'F230': r'gū|/\U000f018bku/|\[[^\]]+\]',
    'F231': r'kọ[̀́]?|/[^/ ]+kɔ/|\[[^\]]+\]',
    'F257': r'\[(?![^\]]*vocal folds)[^\]]+\]|/[^/]+/',
    'F264': r'\[\[[^\]]+\]\]|\[[^\]]+\]',
    'F275': r'[α-ωῆώό]+ ⟨[^⟩]+⟩',
    'F279': r'\[(?:Ch|ɑ|ᴀ)\]',
    'F280': r'[iu]\u032f|[ĭŭ]|/p/|/ˈ[^/]+/',
    # "Sioux/Lakota" is a language name, not the left delimiter of a transcription.
    'F294': r'/i, e, a, o, u/|/u/|/ɯ/',
    # Six repetitions deliberately alternate typefaces. Only the first uses ordinary letters.
    'F313': r'fall, dog, play, tomorrow|‹[^›]+›',
})
SKIP_MARKUP_CH2={'F292','F304','F329'}  # Glosses and the editorial insertion in ton[em]es.
# Figure 2.11 remains editable. The extra plate after F362 is the unnumbered
# "necklace" of vowels shown below the same sequence in the running text.
SECOND_PLATES={i:i+1 for i in (336,340,348,354,358,362,369,373,376,385,395)}
PLATES.update({f'F{i}':[f'F{p}'] for i,p in SECOND_PLATES.items()})
BRACKETS=r'\[\[[^\]]+\]\]|\[[^\]]+\]'
SLASHES=r'//[^/]+//|/[^/]+/'
ANGLES=r'⟨[^⟩]+⟩'
PRINT_ANGLES=r'\U000f018d[^\U000f0191]+\U000f0191'
SPECIAL.update({
    'F338':r'\U000f0238|'+BRACKETS,
    'F339':ANGLES+'|'+BRACKETS,
    'F346':r'\U000f0238',
    'F362':BRACKETS+'|'+ANGLES+r'|\U000f0240-i-[^ .]+\U000f0241',
    'F364':BRACKETS+'|'+ANGLES,
    'F392':r'°|⁕|‹&›',
    'F403':SLASHES+'|'+BRACKETS,
    'F404':BRACKETS, 'F405':BRACKETS,
    'F406':ANGLES+'|'+PRINT_ANGLES,
    'F415':PRINT_ANGLES+'|'+BRACKETS,
    'F417':ANGLES, 'F424':BRACKETS, 'F425':SLASHES,
    # The italic mistakes in §2.20 are deliberately printed as examples.
    # Group the whole incorrect transcription before taking isolated signs.
    'F433':r'[\U000f0000-\U0010fffd]+|/[^/]+/',
    'F434':BRACKETS+r'|[\U000f0000-\U0010fffd]',
})
SECOND_COUNTS={
    294:3,313:6,316:9,317:3,318:5,319:1,321:10,322:3,
    334:2,335:5,338:3,339:4,342:5,343:3,346:1,352:1,356:4,357:16,362:7,364:6,
    367:1,369:2,373:3,375:2,376:2,382:5,385:2,387:2,392:3,394:3,
    402:4,403:4,404:4,405:4,406:3,415:17,**dict.fromkeys(range(417,427),1),
    **dict.fromkeys(range(427,431),4),433:13,434:14,435:11,436:5,
}
SPECIAL.update({
    'F453':r'ōs, ōris|ὀρός|orós',
    # The third face contains NBSP. The last two include a single angle quote.
    'F479':r'[‹›]:-\(|:-\)|;-\)|:\xa0\)|:o\)|:-\(|:o\(',
    # Keep the full chain, including its two arrows and graphemic delimiters.
    'F487':r'\[[^\]]+\] → /[^/]+/ → ⟨o⟩|'+BRACKETS+'|'+SLASHES,
    'F488':r'/ˈ[^/]+/|'+BRACKETS,  # Ignore the slash within NPT/HPh.
    'F489':r'fines and phones|tines and tones|p’s and q’s',
})
THIRD_COUNTS={438:2,453:3,464:3,466:9,472:2,479:8,487:3,488:2,489:3}
FOURTH_PLATES={i:i+1 for i in (495,498,502,525,554)}
PLATES.update({f'F{i}':[f'F{p}'] for i,p in FOURTH_PLATES.items()})
# The narrow larynx symbols occur outside transcriptions. Preserve their
# different internal hatching, and match a bracketed group before its parts.
LARYNGOID=r'[\U000f02e5-\U000f02e8]'
SPECIAL.update({
    'F513':r'ħaal|ħ|нет',
    'F518':BRACKETS+r'|kēkídi|κηκίδι',
    'F521':r'\b[VIΛ]\b',
    'F522':r'[¹²]∕₃',
    'F523':r'[1-4]00 c/s',
    'F528':r'\[(?!consisting)[^\]]+\]|'+SLASHES+'|'+LARYNGOID,
    'F529':BRACKETS+'|'+SLASHES+'|'+LARYNGOID,
    'F530':BRACKETS+'|'+SLASHES+'|'+LARYNGOID+r'|bàba|bàgōng',
    'F536':PRINT_ANGLES, 'F537':PRINT_ANGLES, 'F538':PRINT_ANGLES,
    'F571':r'\bC\b',
    'F574':BRACKETS,
})
FOURTH_COUNTS={
    513:3,516:1,517:1,518:6,521:3,522:2,523:4,524:10,527:2,528:10,
    529:7,530:9,532:1,533:8,534:1,535:4,536:3,537:2,538:3,540:1,
    541:1,542:2,543:2,545:1,547:2,552:3,566:2,567:6,570:4,571:3,
    572:4,573:3,574:5,576:8,
}
FIFTH_PLATES={i:i+1 for i in (593,598,602)}
PLATES.update({f'F{i}':[f'F{p}'] for i,p in FIFTH_PLATES.items()})
SPECIAL.update({
    'F585':BRACKETS+r'|mi-a, mi-o, mi-e',
    'F588':r'\blill\b|'+BRACKETS,
})
FIFTH_COUNTS={582:2,583:4,584:14,585:5,586:14,588:2,589:1,590:4,591:5,
              592:10,593:3,595:2,596:6}
SIXTH_PLATES={i:i+1 for i in (613,619,630,636,639,641,648,651,654,657,667,
                              671,675,683,688,692,695,719,721,728,730,736)}
PLATES.update({f'F{i}':[f'F{p}'] for i,p in SIXTH_PLATES.items()})
# §6.4.5 uses two standalone pitch diagrams and two forms of uppercase D
# outside transcriptions. Keep those glyphs, as well as accents on examples.
PITCH_DIAGRAM=r'[\U000f0335\U000f0336]'
SPECIAL.update({
    'F611':BRACKETS+'|'+SLASHES+'|'+ANGLES,
    'F624':r'\bleasure\b|'+SLASHES,
    'F628':r'(?!)',  # up/down, front/back
    'F645':SLASHES,  # A bracketed explanation follows the example.
    'F704':SLASHES+r'|\bterminó\b',
    'F705':SLASHES+r'|\b(?:termino|término|principi|princípi|príncipi)\b',
    'F716':SLASHES+r'|ró, ro, rò',
    'F717':SLASHES+r'|mā, má, mǎ, mà',
    'F727':BRACKETS+'|'+PITCH_DIAGRAM,
    'F734':SLASHES+'|'+BRACKETS+r'|D[\U000f028b\U000f0337]',
    'F735':PITCH_DIAGRAM,
})
SIXTH_COUNTS={
    609:3,611:19,615:9,616:7,618:1,624:8,625:8,626:11,632:1,635:4,638:13,
    643:7,644:6,645:1,646:2,650:5,653:10,656:5,659:5,660:3,666:2,669:2,
    673:2,678:5,679:4,680:4,682:2,686:4,687:3,690:7,694:5,698:7,699:6,
    700:8,702:8,704:4,705:14,706:5,708:4,709:2,710:6,712:10,713:6,714:2,
    716:2,717:2,725:3,726:3,727:5,732:6,733:4,734:7,735:2,739:12,740:1,
    741:4,
}
# F454 contains the editorial prefix of [re]producing.
SKIP_MARKUP={'F183','F193','F218','F233','F238','F241','F251','F256','F261','F284','F454'}
SKIP_MARKUP.update({'F504','F512','F551'})  # In-line editorial clarifications.
FIRST_NOTE_KEYS=('F169','F173','F202','F244','F257','F286')
FIRST_COUNTS={158:2,162:1,163:13,164:8,169:1,188:1,225:2,226:4,227:3,
              229:3,230:3,231:14,257:20,264:7,269:6,271:3,272:3,273:3,
              274:8,275:3,277:11,279:3,280:6,286:2}
TAG = re.compile(r'(@\d+|\*[^*]+\*|(?:can|off)IPA|can(?=@\d)|\(can\)IPA)')
INK, GREEN, BLUE, MUTED = '1B2935', '04675F', '223F59', '516476'
TNR, SERIF, SANS = 'Times New Roman','SimSun','Microsoft YaHei'


@dataclass(frozen=True)
class Edition:
    stem: str
    name: str
    header: str
    intro: str
    groups: dict
    lock: Path | None


SAMPLE=Edition('NPT-ZH','第一辑','中文试译   01',INTRO,GROUPS,LOCK)
FIRST=Edition('NPT-ZH-0-1','前言与第 1 章','前言与第 1 章',
              '译自《自然语音学与音调学》。前言署于 2007 年，文中的设备、网址和版本说明沿用原书。例音按 canIPA 原样排印。',
              {'F148':('前言','§0.1–0.11','FIRST  ·  PDF 5–10'),
               'F194':('第 1 章','§1.1–1.19','FIRST  ·  PDF 11–26')},
              WORK/'zh-0-1-sources.tsv')


SECOND=Edition('NPT-ZH-2','第 2 章','第 2 章',
               '例音沿用原书的 canIPA 记法。图中保留原标注，图下另附中文译注。图 2.11 按原页逐行排印。§2.20 的斜体和近形字是作者用来说明手写误区的例子。',
               {'F288':('第 2 章','§2.1–2.20','FIRST  ·  PDF 27–44')},
               WORK/'zh-2-sources.tsv')


THIRD=Edition('NPT-ZH-3','第 3 章','第 3 章',
              '本章从听辨、发音讲到连贯说话和拼写。例音沿用原书的 canIPA 记法。正文中的第一人称和评论均出自原作者，另附的说明标作“译注”。',
              {'F437':('第 3 章','§3.1.1–3.2.11','FIRST  ·  PDF 45–55')},
              WORK/'zh-3-sources.tsv')


FOURTH=Edition('NPT-ZH-4','第 4 章','第 4 章',
               '图内保留原书的字母、编号和音标，图下注明中文名称。图 4.4 有两处与正文说法不合，见 §4.1.7.2 和 §4.1.8 的译注。',
               {'F492':('第 4 章','§4.1.1–4.2.5','FIRST  ·  PDF 56–68')},
               WORK/'zh-4-sources.tsv')


FIFTH=Edition('NPT-ZH-5','第 5 章','第 5 章',
              '本章区分元音、辅音在音系里的作用和实际的发音。双元音与音节的划分沿用作者的分析。图 5.1 右栏的两个符号可与 §5.6 末尾对照。',
              {'F577':('第 5 章','§5.1–5.7','FIRST  ·  PDF 69–72')},
              WORK/'zh-5-sources.tsv')


SIXTH=Edition('NPT-ZH-6','第 6 章','第 6 章',
              '本章从舌位和唇形讲到声调与语调。图中保留原书音标，图下注明读法。例词、转写或图文有出入的地方另加译注。',
              {'F604':('第 6 章','§6.0–6.4.5.4','FIRST  ·  PDF 73–90')},
              WORK/'zh-6-sources.tsv')


SEVENTH=Edition('NPT-ZH-7','第 7 章','第 7 章',
                '本章对照官方国际音标、作者的 canIPA 和其他标音体系。两张对照表按列阅读。涉及同一符号的不同印法时，请参看所附原页字样。正文的评价出自原作者。',
                {'M1':('第 7 章','§7.0–7.45','MAIN  ·  PDF 1–30')},
                WORK/'zh-7-sources.tsv')
PLATES.update({f'M{i}':[f'M{p}'] for i,p in seven.PLATES.items()})

EIGHTH=Edition('NPT-ZH-8','第 8 章','第 8 章',
               '元音图、例词、构音练习和双元音分析，附中间音值与特殊构音。请将音标与图中的舌位、唇形对照阅读。原书两处 §8.38 均照录，分别讨论半软腭化和不同人声。',
               {'M354':('第 8 章','§8.1–8.31','MAIN  ·  PDF 31–61'),
                'M717':('第 8 章附录','§8.32–8.39','MAIN  ·  PDF 62–67')},
               WORK/'zh-8-sources.tsv')
PLATES.update({f'M{i}':[f'M{p}' for p in group] for i,group in eight.PLATES.items()})

NINTH=Edition('NPT-ZH-9','第 9 章','第 9 章',
              '从唇形、舌位和气流辨认辅音音素。§9.5 附九种位移图标的放大对照表。看舌尖动作可翻到图 9.2.3，查构音部位可翻到章末图 9.2.4。例音沿用原书的 canIPA 记法。',
              {'M760':('第 9 章','§9.1–9.33','MAIN  ·  PDF 68–90')},
              WORK/'zh-9-sources.tsv')
PLATES.update({f'M{i}':[f'M{p}'] for i,p in nine.PLATES.items()})
TENTH=Edition('NPT-ZH-10','第 10 章','第 10 章',
              '先读 §10.1 的标音说明，再按构音方式查清单和配图。§10.9 附录把相近的音放在一起比较，另谈送气、协同构音和唇形。原书清单与图版有重号和错号，译稿保留两处的原号。',
              {'M929':('第 10 章','§10.01–10.8.6','MAIN  ·  PDF 91–131'),
               'M1755':('第 10 章附录','§10.9.1–10.9.22','MAIN  ·  PDF 132–145')},
              WORK/'zh-10-sources.tsv')
PLATES.update({f'M{i}':[f'M{p}' for p in group] for i,group in ten.PLATES.items()})
ELEVENTH=Edition('NPT-ZH-11','第 11 章','第 11 章',
                 '从连续说话时舌头和双唇的动作入手，比较几种除阻和气流机制。§11.17 有检验鼻化的练习。章末附两页通用符号的释义。',
                 {'M1844':('第 11 章','§11.1–11.22','MAIN  ·  PDF 146–167')},
                 WORK/'zh-11-sources.tsv')
PLATES.update({f'M{i}':[f'M{p}' for p in group] for i,group in eleven.PLATES.items()})
TWELFTH=Edition('NPT-ZH-12','第 12 章','第 12 章',
                '本章从音节的划分讲到音长、声调和重音。图 12.1 的例音按音节性排列。练习音高时，可对着图 12.4 和图 12.5 读。书页从《自然音调学》扉页重新起算。',
                {'M2163':('自然音调学','2015 年修订版','MAIN  ·  PDF 168'),
                 'M2173':('第 12 章','§12.1–12.27','MAIN  ·  PDF 169–193')},
                WORK/'zh-12-sources.tsv')
PLATES.update({f'M{i}':[f'M{p}' for p in group] for i,group in twelve.PLATES.items()})
THIRTEENTH=Edition('NPT-ZH-13','第 13 章','第 13 章',
                   '本章讲语调。可以先照着图 13.2.1 读四遍 see you on Saturday，再对照图 13.3 和图 13.4，听听一句话从哪里开始有了问句的味道。§13.27 和 §13.30 各有三种读法可供比较。',
                   {'M2388':('第 13 章','§13.1–13.34','MAIN  ·  PDF 194–217')},
                   WORK/'zh-13-sources.tsv')
PLATES.update({f'M{i}':[f'M{p}' for p in group] for i,group in thirteen.PLATES.items()})
FOURTEENTH=Edition('NPT-ZH-14','第 14 章','第 14 章',
                   '本章讨论说话时流露的态度、心境和个人嗓音特点。先试着用不同的口气读 §14.3 的例句，再看图 14.1 里音域怎样变化。章末两幅个人嗓音图附有按原图编号排的中文索引。',
                   {'M2602':('第 14 章','§14.0–14.8','MAIN  ·  PDF 218–227')},
                   WORK/'zh-14-sources.tsv')
PLATES.update({f'M{i}':[f'M{p}' for p in group] for i,group in fourteen.PLATES.items()})
TWENTY_SECOND=Edition('NPT-ZH-22','第 22 章','第 22 章',
                      '本章按地理路线介绍八十一种语言及其历史阶段。作者用 V、C、N 分别表示元音、辅音和鼻音。斜线里标音位，方括号里标具体读法。各项构拟和分类依原书，另加的说明标作“译注”。',
                      {'D1':('第 22 章','§22.0.1–22.81','上卷、下卷  ·  书页 439–482')},
                      WORK/'zh-22-sources.tsv')
for i,group in twenty_two.PLATES.items():
    plates=[f'D{p}' for p in group]
    assert PLATES.setdefault(f'D{i}',plates)==plates
MAIN_EDITIONS=(SEVENTH,EIGHTH,NINTH,TENTH,ELEVENTH,TWELFTH,THIRTEENTH,FOURTEENTH)
ORNAMENT_MARKS=ten.ORNAMENT_MARKS|eleven.ORNAMENT_MARKS|twelve.ORNAMENT_MARKS|thirteen.ORNAMENT_MARKS|fourteen.ORNAMENT_MARKS

VOLUMES=(FIRST,SECOND,THIRD,FOURTH,FIFTH)
COLLECTION=Edition('NPT-ZH-0-5','前言至第 5 章','前言至第 5 章',
                   '本册译自 Luciano Canepari《自然语音学与音调学》。原书的例音、图版和 canIPA 记法随文保留。正文第一人称为原作者自称，另附的说明标作“译注”。',
                   {k:v for part in VOLUMES for k,v in part.groups.items()},None)
THROUGH_SIX=Edition('NPT-ZH-0-6','前言至第 6 章','前言至第 6 章',COLLECTION.intro,
                    COLLECTION.groups|SIXTH.groups,None)
COLLECTIONS=(COLLECTION,THROUGH_SIX)


CHAPTERS={
    '2':(range(288,437),SECOND_PLATES,SECOND_COUNTS),
    '3':(range(437,492),{},THIRD_COUNTS),
    '4':(range(492,577),FOURTH_PLATES,FOURTH_COUNTS),
    '5':(range(577,604),FIFTH_PLATES,FIFTH_COUNTS),
    '6':(range(604,742),SIXTH_PLATES,SIXTH_COUNTS),
    '7':(seven.ORDER,seven.PLATES,seven.COUNTS),
    '8':(eight.ORDER,{},eight.COUNTS),
    '9':(nine.ORDER,nine.PLATES,nine.COUNTS),
    '10':(ten.ORDER,{},None),
    '11':(eleven.ORDER,{},None),
    '12':(twelve.ORDER,{},None),
    '13':(thirteen.ORDER,{},None),
    '14':(fourteen.ORDER,{},fourteen.COUNTS),
    '22':(twenty_two.ORDER,{},None),
}


def select_edition():
    parser=argparse.ArgumentParser(description=__doc__)
    modes=parser.add_mutually_exclusive_group()
    for name,edition in [('first',FIRST),('second',SECOND),('third',THIRD),
                         ('fourth',FOURTH),('fifth',FIFTH),('sixth',SIXTH),
                         ('seventh',SEVENTH),('eighth',EIGHTH),('ninth',NINTH),
                         ('tenth',TENTH),('eleventh',ELEVENTH),('twelfth',TWELFTH),
                         ('thirteenth',THIRTEENTH),('fourteenth',FOURTEENTH),('twenty-second',TWENTY_SECOND),
                         ('through-five',COLLECTION),('through-six',THROUGH_SIX)]:
        modes.add_argument('--'+name,dest='edition',action='store_const',const=edition,
                           help='Compile '+edition.name)
    parser.set_defaults(edition=SAMPLE)
    return parser.parse_args().edition


def source_lines(edition):
    def read(path):
        return [line.split(' ',1) for line in path.read_text(encoding='utf-8-sig').splitlines() if line.strip()]
    if edition not in (SAMPLE,FIRST):
        number=edition.stem.rsplit('-',1)[1]
        span,plates,_=CHAPTERS[number]
        draft=read(WORK/('zh-'+number+'.txt'))
        prefix='D' if edition==TWENTY_SECOND else 'M' if edition in MAIN_EDITIONS else 'F'
        assert [r[0] for r in draft]==[f'{prefix}{i}' for i in span if i not in plates.values()]
        return draft
    draft=read(SOURCE)
    if edition==FIRST:
        draft=[r for r in draft if r[0].startswith('F')]+read(WORK/'zh-0-1.txt')
        draft.sort(key=lambda r:int(r[0][1:]))
        assert [r[0] for r in draft]==['F'+str(i) for i in range(148,288)]
    return draft


@dataclass(frozen=True)
class Piece:
    text: str
    font: str = ''
    italic: bool = False
    bold: bool = False
    sup: bool = False
    token: int = 0
    sub: bool = False


def join(parts):
    return ''.join(p.text for p in parts)


def unalias():
    return {v:PLAIN.get(chr(k),chr(k)) for k,v in mapping().items()}


def source_pieces(p):
    return [Piece(r.text, 'Segoe UI Symbol' if r.text=='∅' else r.font.name, bool(r.italic), bool(r.bold),
                  bool(r.font.superscript),sub=bool(r.font.subscript)) for r in p.runs if r.text]


def body_paragraphs(doc):
    """Iterate in document order, including the paragraphs inside tables."""
    return (Paragraph(p,doc) for p in doc.element.body.xpath('.//w:p'))


def example_ranges(key,raw,reverse):
    """Offsets in the original WPS paragraph, including repeated examples."""
    if key in SKIP_MARKUP or key in SKIP_MARKUP_CH2:
        return
    # Keep character indices in DOCX space. Expanding 'Ch' before slicing would shift them.
    if key.startswith('D'):
        decoded=raw.translate({k:v if len(v)==1 else ' ' for k,v in reverse.items()})
        yield from twenty_two.ranges(int(key[1:]),decoded)
        return
    if key.startswith('M') and (int(key[1:])<=928 or 950<=int(key[1:])<=2673):
        # Do not mistake a WPS abbreviation for a private phonetic symbol.
        decoded=raw.translate({k:v if len(v)==1 else ' ' for k,v in reverse.items()})
        index=int(key[1:])
        chapter=(seven if index<=353 else eight if index<=759 else nine if index<=928
                 else ten if index<=1843 else eleven if index<=2162
                 else twelve if index<=2387 else thirteen if index<=2601 else fourteen)
        yield from chapter.ranges(index,decoded)
        return
    decoded = raw.translate({k:v for k,v in reverse.items() if len(v)==1})
    for m in re.finditer(SPECIAL.get(key,EXAMPLE),decoded):
        if (key=='F198' and m[0]=='[m]') or (key=='F205' and 'HPr' in m[0]):
            continue
        yield m.span()


def examples(key,parts,reverse):
    """Select spans from WPS runs, preserving font fallback and raised characters."""
    raw=join(parts)
    spans=[]
    for left,right in example_ranges(key,raw,reverse):
        a,b=left,right
        items=[]
        for piece in parts:
            start,end=max(0,a),min(b,len(piece.text))
            if start<end:
                items.append(Piece(piece.text[start:end],piece.font,piece.italic,
                                   piece.bold,piece.sup,len(spans)+1,piece.sub))
            a-=len(piece.text)
            b-=len(piece.text)
            if b<=0:
                break
        assert join(items)==raw[left:right]
        spans.append(items)
    return spans


def translate(key,zh,spans):
    out=[]
    ids=[]
    for v in TAG.split(zh):
        if not v:
            continue
        if v.startswith('@'):
            n=int(v[1:])
            ids.append(n)
            assert 1<=n<=len(spans),(key,n,len(spans))
            out.extend(spans[n-1])
        elif v.startswith('*'):
            out.append(Piece(v[1:-1],TNR,True))
        elif v in ('canIPA','offIPA','(can)IPA'):
            out.extend([Piece(v[:-3],TNR,True,sup=True),Piece('IPA',TNR,True)])
        elif v=='can':
            out.append(Piece(v,TNR,True,sup=True))
        else:
            assert not re.search(r'[@*\ue000-\uf8ff\U000f0000-\U0010fffd]',v),key
            out.append(Piece(v))
    assert ids==list(range(1,len(spans)+1)),(key,ids,len(spans))
    return out


@dataclass
class Item:
    key: str
    src: list
    en: list
    zh: list
    spans: list
    images: list
    figure: dict = None
    note: str = ''

    @property
    def mark(self):
        return self.src[0]['bookmark']

    @property
    def role(self):
        return self.src[0]['role']

    @property
    def pages(self):
        key='source_page' if self.key[0]=='D' else 'pdf_page'
        return '–'.join(dict.fromkeys(r[key] for r in self.src))


def rows(path):
    with path.open(encoding='utf-8-sig',newline='') as f:
        return list(csv.DictReader(f,delimiter='\t'))


def save_table(path,table):
    with path.open('w',encoding='utf-8-sig',newline='') as f:
        csv.writer(f,delimiter='\t',lineterminator='\n').writerows(table)


def save_alignment(edition,items,reverse):
    table=[['段落','首书签','末书签','原文件页','例音及符号组','英文母稿','中文译文']]
    for x in items:
        table.append([x.key,x.mark,x.src[-1]['bookmark'],x.pages,len(x.spans),
                      join(x.en).translate(reverse),join(x.zh).translate(reverse)])
    save_table(WORK/(edition.stem+'-aligned.tsv'),table)


def collect(edition=COLLECTION):
    """Use the same source locks as the separate editions. Include each source mark once."""
    if edition==THROUGH_SIX:
        parts,end,count,sections,examples,total=(*VOLUMES,SIXTH),90,553,116,995,3388
    else:
        parts,end,count,sections,examples,total=VOLUMES,72,437,91,694,2756
    items=[x for part in parts for x in build(part)]
    assert [x.key for x in items if x.role=='title']==list(edition.groups)
    assert len(items)==count and sum(x.role=='section' for x in items)==sections
    assert sum(len(x.spans) for x in items)==examples
    marks=[m for x in items for m in [*(r['bookmark'] for r in x.src),*(im[0] for im in x.images)]]
    # F501 continues onto p. 58 before the caption and plate at the foot of
    # p. 57. Compare in DOCX reading order while preserving line order within it.
    source=[r for r in rows(WORK/'NPT-First.tsv') if r['bookmark'] and 5<=int(r['pdf_page'])<=end]
    index=[r['bookmark'] for r in sorted(source,key=lambda r:int(r['docx_paragraph']))]
    assert len(set(marks))==total and marks==index
    save_alignment(edition,items,unalias())
    return items


def restore_small_cap_l(item,word,offset):
    """Correct a misread small-cap L in the edition only, keeping the source hash."""
    before=join(item.en)
    assert before.count(word)==1 and word[offset]=='T' and not item.spans
    pos=before.index(word)+offset
    for j,part in enumerate(item.en):
        if pos<len(part.text):
            item.en[j]=replace(part,text=part.text[:pos]+'L'+part.text[pos+1:])
            break
        pos-=len(part.text)
    assert join(item.en)==before.replace(word,word[:offset]+'L'+word[offset+1:])


def build(edition=SAMPLE):
    if edition in COLLECTIONS:
        return collect(edition)
    reverse=unalias()
    draft=source_lines(edition)
    number=edition.stem.rsplit('-',1)[1]
    notes={}
    glosses={}
    if edition in (SAMPLE,FIRST):
        # The sample and the complete edition share the same source keys.
        # Only include notes for passages that actually occur in this edition.
        keyed=rows(WORK/'zh-0-1-notes.tsv')
        assert tuple(r['段落'] for r in keyed)==FIRST_NOTE_KEYS
        selected={key for key,_ in draft}
        glosses={r['段落']:r['译注'] for r in keyed if r['段落'] in selected}
    if edition in (THIRD,FOURTH,FIFTH,SIXTH,*MAIN_EDITIONS,TWENTY_SECOND):
        keyed=rows(WORK/('zh-'+number+'-notes.tsv'))
        expected={'3':['F438','F489','F490','F491'],'4':['F529','F538'],
                  '5':['F584','F586'],'7':[f'M{i}' for i in seven.NOTES],
                  '8':[f'M{i}' for i in eight.NOTES],
                  '9':[f'M{i}' for i in nine.NOTES],
                  '10':[f'M{i}' for i in ten.NOTES],
                  '11':[f'M{i}' for i in eleven.NOTES],
                  '12':[f'M{i}' for i in twelve.NOTES],
                  '13':[f'M{i}' for i in thirteen.NOTES],
                  '14':[f'M{i}' for i in fourteen.NOTES],
                  '22':[f'D{i}' for i in twenty_two.NOTES],
                  '6':['F612','F624','F626','F645','F686','F705','F712','F732','F739']}[number]
        assert [r['段落'] for r in keyed]==expected
        glosses={r['段落']:r['译注'] for r in keyed}
    if edition in (SECOND,FOURTH,FIFTH,SIXTH,*MAIN_EDITIONS):
        keyed=rows(WORK/('zh-'+number+'-figures.tsv'))
        expected=(*SECOND_PLATES,416) if edition==SECOND else CHAPTERS[number][1]
        if edition==TENTH:
            expected=ten.CAPTIONS
        if edition==ELEVENTH:
            expected=eleven.CAPTIONS
        if edition==TWELFTH:
            expected=twelve.CAPTIONS
        if edition==THIRTEENTH:
            expected=thirteen.CAPTIONS
        if edition==FOURTEENTH:
            expected=fourteen.CAPTIONS
        prefix='M' if edition in MAIN_EDITIONS else 'F'
        if edition==EIGHTH:
            expected=sorted([*eight.PLATES,553])
        assert [r['段落'] for r in keyed]==[f'{prefix}{i}' for i in expected]
        notes={r['段落']:r for r in keyed}
    assert len(draft)==len(dict(draft))
    result={}
    pins=[['id','start','end','canonical_sha256','illustrations_sha256']]
    for code,stem in STEM.items():
        if not any(k[0]==code for k,_ in draft):
            continue
        base=WORK/('NPT-'+stem)
        records=defaultdict(list)
        for r in rows(base.with_suffix('.tsv')):
            if r['bookmark'] and r['docx_paragraph']:
                records[code+r['docx_paragraph']].append(r)
        doc=Document(base.with_name(base.name+'-WPS.docx'))
        paras=doc.element.body.xpath('.//w:p')
        for key,zh in draft:
            if key[0]!=code:
                continue
            src=records[key]
            raw=paras[int(key[1:])-1]
            assert raw.xpath('.//w:bookmarkStart/@w:name')==[r['bookmark'] for r in src],key
            en=source_pieces(Paragraph(raw,doc))
            if edition==ELEVENTH and int(key[1:])+2 in eleven.CONTINUATIONS:
                other=int(key[1:])+2
                tail=records[f'M{other}']
                line=paras[other-1]
                assert line.xpath('.//w:bookmarkStart/@w:name')==[r['bookmark'] for r in tail]
                assert join(en).translate(reverse)==src[0]['text']
                src,en=eleven.rejoin(src,en,tail,source_pieces(Paragraph(line,doc)),reverse)
            canonical=join(en).translate(reverse)
            assert canonical==''.join(r['text'] for r in src),key
            spans=examples(key,en,reverse)
            cn=translate(key,zh,spans)
            if edition!=SAMPLE:
                index=int(key[1:])
                if edition not in (FIRST,TENTH,ELEVENTH,TWELFTH,THIRTEENTH,TWENTY_SECOND):
                    counts=CHAPTERS[number][2]
                    assert len(spans)==counts.get(index,0),(key,[join(s) for s in spans])
                if code=='F' and (158<=index<=193 or 224<=index<=287):
                    assert len(spans)==FIRST_COUNTS.get(index,0),(key,[join(s) for s in spans])
                if src[0]['role']=='section':
                    assert canonical.split()[0]==zh.split()[0]+'.',key
                def private(s):
                    return re.findall('[\ue000-\uf8ff\U000f0000-\U0010fffd]',s)
                phonetic=twenty_two.phonetics(index,canonical) if code=='D' else canonical
                if key in ('M2286','M2367','M2513'):
                    assert canonical.count(twelve.EG)==(2 if key=='M2513' else 1)
                    phonetic=canonical.replace(twelve.EG,'')
                assert private(phonetic)==private(join(cn).translate(reverse)),key
            images=[]
            for fig in PLATES.get(key,[]):
                if edition==SAMPLE and key=='M949':
                    continue
                pic=paras[int(fig[1:])-1]
                rid,=pic.xpath('.//a:blip/@r:embed')
                w,=pic.xpath('.//wp:extent/@cx')
                h,=pic.xpath('.//wp:extent/@cy')
                mark,=pic.xpath('.//w:bookmarkStart/@w:name')
                assert mark==records[fig][0]['bookmark']
                data=doc.part.related_parts[rid].blob
                images.append((mark,data,int(w)/12700,int(h)/12700))
            pins.append([key,src[0]['bookmark'],src[-1]['bookmark'],
                         sha256(canonical.encode()).hexdigest(),
                         ','.join(sha256(d).hexdigest() for _,d,_,_ in images)])
            if key in notes and key!='F362':
                assert zh.split('　')[0]==notes[key]['图题'],key
            result[key]=Item(key,src,en,cn,spans,images,notes.get(key),glosses.get(key,''))
    items=[result[k] for k,_ in draft]
    assert [x.key for x in items if x.key in edition.groups]==list(edition.groups)
    if edition==TWENTY_SECOND:
        sections=[x for x in items if x.role=='section']
        assert [join(x.zh).split()[0] for x in sections]==list(twenty_two.TOPICS)
        assert [int(x.key[1:]) for x in sections]==list(twenty_two.SECTIONS)
        for x,title in zip(sections[3:],list(twenty_two.TOPICS.values())[3:],strict=True):
            assert join(x.zh).split(' ',1)[1].startswith(title)
        order=[m for x in items for m in [*(r['bookmark'] for r in x.src),*(a[0] for a in x.images)]]
        # Source lines follow PDF pages. Some prose continues across the
        # page break before the two intervening plates in the WPS edition.
        original=[r for r in rows(WORK/'NPT-22.tsv') if r['bookmark']]
        assert len(set(order))==len(order)==len(original)==753
        assert order==[r['bookmark'] for r in sorted(original,key=lambda r:int(r['docx_paragraph']))]
        assert sum(len(x.spans) for x in items)==781
        if LOCK.exists():
            with LOCK.open(encoding='utf-8-sig',newline='') as f:
                initial=[r for r in csv.reader(f,delimiter='\t') if r[0].startswith('D')]
            assert len(initial)==3 and initial==[r for r in pins if r[0] in {q[0] for q in initial}]
    if edition==FOURTEENTH:
        assert [join(x.zh).split()[0] for x in items if x.role=='section']==list(fourteen.TOPICS)
        assert [int(x.key[1:]) for x in items if x.role=='caption']==list(fourteen.CAPTIONS)
        marks=[m for x in items for m in [*(r['bookmark'] for r in x.src),*(im[0] for im in x.images)]]
        source=[r for r in rows(WORK/'NPT-Main.tsv') if 218<=int(r['pdf_page'])<=227 and r['bookmark']]
        assert len(set(marks))==248 and marks==[r['bookmark'] for r in sorted(source,key=lambda r:int(r['docx_paragraph']))]
        assert sum(len(x.spans) for x in items)==51
        assert join(result['M2654'].en).translate(reverse).startswith('fig 4.7.')
        assert join(result['M2654'].zh).startswith('图 14.7　')
    if edition==THIRTEENTH:
        assert [join(x.zh).split()[0] for x in items if x.role=='section']==list(thirteen.TOPICS)
        assert [int(x.key[1:]) for x in items if x.role=='caption']==list(thirteen.CAPTIONS)
        marks=[m for x in items for m in [*(r['bookmark'] for r in x.src),*(im[0] for im in x.images)]]
        source=[r for r in rows(WORK/'NPT-Main.tsv') if 194<=int(r['pdf_page'])<=217 and r['bookmark']]
        assert len(set(marks))==894 and marks==[r['bookmark'] for r in sorted(source,key=lambda r:int(r['docx_paragraph']))]
        assert sum(len(x.spans) for x in items)==275
    if edition==TWELFTH:
        # MAIN p. 171 (printed p. 4), first group in fig 12.1.
        restore_small_cap_l(result['M2195'],'VOCATIC',4)
        assert [join(x.zh).split()[0] for x in items if x.role=='section']==list(twelve.TOPICS)
        assert [int(x.key[1:]) for x in items if x.role=='caption']==list(twelve.CAPTIONS)
        assert {int(x.key[1:]) for x in items if x.role=='cell'}==twelve.CELLS
        marks=[m for x in items for m in [*(r['bookmark'] for r in x.src),*(im[0] for im in x.images)]]
        source=[r for r in rows(WORK/'NPT-Main.tsv') if 168<=int(r['pdf_page'])<=193 and r['bookmark']]
        assert len(set(marks))==979 and marks==[r['bookmark'] for r in sorted(source,key=lambda r:int(r['docx_paragraph']))]
        assert sum(len(x.spans) for x in items)==594
        assert [sum(p.sup for x in items for p in getattr(x,l)) for l in ('en','zh')]==[10,10]
        if LOCK.exists():
            original=[r for r in csv.reader(LOCK.read_text(encoding='utf-8-sig').splitlines(),delimiter='\t')
                      if r[0] in result]
            assert original==pins[9:17]
    if edition==ELEVENTH:
        assert [join(x.zh).split()[0] for x in items if x.role=='section']==list(eleven.TOPICS)
        assert [int(x.key[1:]) for x in items if x.role=='caption']==list(eleven.CAPTIONS)
        assert {int(x.key[1:]) for x in items if x.role=='cell'}==eleven.CELLS
        marks=[m for x in items for m in [*(r['bookmark'] for r in x.src),*(im[0] for im in x.images)]]
        source=[r['bookmark'] for r in rows(WORK/'NPT-Main.tsv') if 146<=int(r['pdf_page'])<=167 and r['bookmark']]
        assert len(marks)==len(set(marks))==915 and set(marks)==set(source)
        assert sum(len(x.spans) for x in items)==615
        for lang in ('en','zh'):
            parts=[p for x in items for p in getattr(x,lang)]
            assert (sum(p.sub for p in parts),sum(p.sup for p in parts))==(54,29)
    if edition==TENTH:
        assert [join(x.zh).split()[0] for x in items if x.role=='section']==ten.section_numbers()
        assert [int(x.key[1:]) for x in items if x.role=='caption']==list(ten.CAPTIONS)
        marks=[m for x in items for m in [*(r['bookmark'] for r in x.src),*(im[0] for im in x.images)]]
        # Figures interrupt M1786, M1815 and M1818 in the printed text.
        source=[r for r in rows(WORK/'NPT-Main.tsv') if 91<=int(r['pdf_page'])<=145 and r['bookmark']]
        index=sorted(source,key=lambda r:int(r['docx_paragraph']))
        assert len(set(marks))==1272 and marks==[r['bookmark'] for r in index]
        entries=[x for x in items if x.role=='item']
        assert len(items)==837 and len(entries)==650 and all(x.spans for x in entries)
        assert sum(len(x.spans) for x in entries)==1621
        assert sum(len(x.spans) for x in items)==1949
        if LOCK.exists():
            sample=[r for r in csv.reader(LOCK.read_text(encoding='utf-8-sig').splitlines(),delimiter='\t')
                    if r[0] in result]
            assert sample==pins[1:18]+[pins[18][:-1]+['']]  # Sample omits the final ornament.
    if edition==NINTH:
        assert [join(x.zh).split()[0] for x in items if x.role=='section']==[f'9.{n}' for n in range(1,34)]
        assert [int(x.key[1:]) for x in items if x.role=='caption']==list(nine.PLATES)
        assert len(items)==164 and sum(len(x.spans) for x in items)==812
        marks=[m for x in items for m in [*(r['bookmark'] for r in x.src),*(im[0] for im in x.images)]]
        assert len(set(marks))==938 and marks==[r['bookmark'] for r in rows(WORK/'NPT-Main.tsv')
                                                 if 68<=int(r['pdf_page'])<=90 and r['bookmark']]
    if edition==EIGHTH:
        assert [join(x.zh).split()[0] for x in items if x.role=='section']==eight.SECTIONS
        assert {int(x.key[1:]) for x in items if x.role=='cell'}==eight.CELLS
        assert len(items)==378 and sum(len(x.spans) for x in items)==773
        marks=[r['bookmark'] for x in items for r in x.src]+[m for x in items for m,*_ in x.images]
        assert len(marks)==len(set(marks))==1349
        assert set(marks)=={r['bookmark'] for r in rows(WORK/'NPT-Main.tsv')
                            if 31<=int(r['pdf_page'])<=67 and r['bookmark']}
        if LOCK.exists():
            with LOCK.open(encoding='utf-8-sig',newline='') as f:
                sample=[r for r in csv.reader(f,delimiter='\t') if r[0] in result]
            assert sample==pins[1:8]
    if edition==SEVENTH:
        assert [join(x.zh).split()[0] for x in items if x.role=='section']==[f'7.{s}' for s in range(46)]
        assert {int(x.key[1:]) for x in items if x.role=='cell'}==seven.CELLS
        assert len(items)==335 and sum(len(x.spans) for x in items)==913
        marks=[r['bookmark'] for x in items for r in x.src]+[m for x in items for m,*_ in x.images]
        assert len(marks)==len(set(marks))==1242
        assert set(marks)=={r['bookmark'] for r in rows(WORK/'NPT-Main.tsv') if int(r['pdf_page'])<=30 and r['bookmark']}
        # MAIN p. 26 (printed p. 106).
        restore_small_cap_l(result['M331'],'the ATI are',5)
        for key,sample,caption in seven.specimens():
            x=result[key]
            assert not x.figure and not x.note and not x.images
            x.images.append((x.mark+'_print',*sample))
            x.figure=caption
    if edition==SIXTH:
        assert [join(x.zh).split()[0] for x in items if x.role=='section']==[
            '6.0',*(f'6.{p}.{s}' for p,start,count in ((1,1,4),(2,1,4),(3,0,8),(4,1,4))
                     for s in range(start,start+count)),*(f'6.4.5.{s}' for s in range(1,5))]
        assert sum(len(x.src) for x in items)==610
        assert sum(len(x.images) for x in items)==len(SIXTH_PLATES)
    if edition==FIFTH:
        assert [join(x.zh).split()[0] for x in items if x.role=='section']==[
            f'5.{s}' for s in range(1,8)]
        assert sum(len(x.src) for x in items)==157
        assert sum(len(x.images) for x in items)==len(FIFTH_PLATES)
    if edition==FOURTH:
        assert [join(x.zh).split()[0] for x in items if x.role=='section']==[
            *(f'4.1.{s}' for s in range(1,7)), '4.1.7.1','4.1.7.2',
            *(f'4.1.{s}' for s in range(8,13)),*(f'4.2.{s}' for s in range(1,6))]
        assert sum(len(x.src) for x in items)==482
        assert sum(len(x.images) for x in items)==len(FOURTH_PLATES)
    if edition==THIRD:
        assert [join(x.zh).split()[0] for x in items if x.role=='section']==[
            f'3.{part}.{sec}' for part,last in ((1,5),(2,11)) for sec in range(1,last+1)]
        assert sum(len(x.src) for x in items)==455
    if edition==SECOND:
        assert [join(x.zh).split()[0] for x in items if x.role=='section']==[
            f'2.{sec}' for sec in range(1,21)]
        assert [x.key for x in items if x.role=='notation']==[f'F{i}' for i in range(417,431)]
        assert sum(len(x.images) for x in items)==len(SECOND_PLATES)
    if edition==FIRST:
        assert [join(x.zh).split()[0] for x in items if x.role=='section']==[
            f'{ch}.{sec}' for ch,end in ((0,11),(1,19)) for sec in range(1,end+1)]
        # The original sample was checked previously. Do not silently accept a
        # different English passage under one of its 40 reused paragraph IDs.
        if LOCK.exists():
            with LOCK.open(encoding='utf-8-sig',newline='') as f:
                initial=[r for r in csv.reader(f,delimiter='\t') if r[0].startswith('F')]
            assert initial==[r for r in pins if r[0] in {q[0] for q in initial}]
    old=[]
    if edition.lock.exists():
        with edition.lock.open(encoding='utf-8-sig',newline='') as f:
            old=list(csv.reader(f,delimiter='\t'))
        known={r[0] for r in old[1:]}
        assert old==[pins[0]]+[r for r in pins[1:] if r[0] in known],(
            'An existing English paragraph was changed, removed or reordered. Check the source index before rebuilding.')
    if len(pins)>len(old):
        save_table(edition.lock,pins)
    save_alignment(edition,items,reverse)
    print(len(items),'pairs,',sum(len(i.spans) for i in items),'protected spans,',
          sum(len(i.images) for i in items),'plates,',len(rows(TERMS)),'terms')
    return items


def fmt(run,face,size,color,ea=None,bold=False,italic=False,sup=False,sub=False):
    # Some renderers consult only the Latin face, even for a CJK run.
    if ea and re.search(r'[\u3000-\u9fff\uff00-\uffef]',run.text):
        face=ea
    run.font.name=face
    run.font.size=Pt(size)
    run.font.bold=bold
    run.font.italic=italic
    run.font.color.rgb=RGBColor.from_string(color)
    pr=run._r.get_or_add_rPr()
    pr.rFonts.set(qn('w:eastAsia'),ea or face)
    pr.rFonts.set(qn('w:cs'),face)
    if face==WPS_NAME:
        pr.insert(1,element('w:noProof'))
        pr.append(element('w14:ligatures',val='none'))
    if sup:
        run.font.superscript=True
    if sub:
        run.font.subscript=True
    return run


def spacing(p,line,after=5,before=0,together=False,follow=False):
    f=p.paragraph_format
    f.space_before=Pt(before)
    f.space_after=Pt(after)
    f.line_spacing=Pt(line)
    f.widow_control=True
    f.keep_together=together
    f.keep_with_next=follow
    return p


def label(doc,text,size=10,color=GREEN,after=4,before=0,bold=False,follow=True,style=None):
    p=spacing(doc.add_paragraph(style=style),size*1.65,after,before,True,follow)
    fmt(p.add_run(text),'Arial',size,color,SANS,bold)
    return p


def page_setup(doc,dual,edition):
    sec=doc.sections[0]
    sec.page_width,sec.page_height=Pt(595),Pt(842)
    sec.left_margin=sec.right_margin=Pt(57)
    sec.top_margin=Pt(62)
    sec.bottom_margin=Pt(57)
    sec.header_distance=sec.footer_distance=Pt(27)
    doc.core_properties.title='Natural Phonetics & Tonetics · '+edition.name+(' · 中英对读' if dual else ' · 中文试译')
    doc.core_properties.author='SimonCani NPT'
    for style in ('Normal','Heading 1','Heading 2'):
        doc.styles[style].paragraph_format.first_line_indent=Pt(0)
    hdr=spacing(sec.header.paragraphs[0],13,0)
    fmt(hdr.add_run('NATURAL PHONETICS & TONETICS      /      '+edition.header),'Arial',8.5,GREEN,SANS,True)
    p=spacing(sec.footer.paragraphs[0],14,0)
    p.alignment=WD_ALIGN_PARAGRAPH.RIGHT
    fmt(p.add_run(('中英对读' if dual else '中文阅读')+'     ·     '),'Arial',9,MUTED,SANS)
    field=element('w:fldSimple',instr='PAGE')
    r=element('w:r')
    t=element('w:t')
    t.text='1'
    r.append(t)
    field.append(r)
    p._p.append(field)


def bookmark(p,n,name):
    offset=1 if p._p.pPr is not None else 0
    p._p.insert(offset,element('w:bookmarkStart',id=n,name=name))
    p._p.append(element('w:bookmarkEnd',id=n))


def paragraph(doc,item,english,dual,n):
    head=item.role in ('title','subhead')
    small=item.role in ('update','caption')
    new=item.role=='section'
    style={'title':'Heading 1','subhead':'Heading 2'}.get(item.role) if not english else None
    pieces=item.en if english else item.zh
    if english:
        size=12 if head else 10.5 if small else 11.5
        height=15.5 if not head else 18
        color=MUTED
    elif head:
        size=19 if item.role=='title' else 14
        height=30 if item.role=='title' else 24
        color=BLUE
    else:
        size=10 if small else 11.5
        height=16 if small else 18.5
        color=MUTED if small else INK
    p=spacing(doc.add_paragraph(style=style),height,3 if english else 6 if dual else 5,
              5 if (new or head) and (english or not dual) else 0,
              head or small or (english and len(join(pieces))<280),
              head or small or english or bool(item.images) or bool(item.note))
    if english and not head:
        p.paragraph_format.left_indent=Pt(10)
    if item.key.startswith('M') and 2163<=int(item.key[1:])<=2171:
        p.alignment=WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.left_indent=Pt(0)
        if item.key in ('M2163','M2168') and (english or not dual):
            p.paragraph_format.space_before=Pt(23 if dual else 45)
        if item.key in ('M2166','M2171') and not english:
            p.paragraph_format.space_after=Pt(19)
        if not head:
            size=13 if not english else 11
            if item.key in ('M2169','M2171'):
                color=BLUE
            p.paragraph_format.line_spacing=Pt(20)
    if item.images and item.images[0][0].endswith('_print'):
        p.paragraph_format.keep_together=True
    if item.key in ('M200','M322'):
        p.paragraph_format.space_before=Pt(7)
        p.paragraph_format.keep_together=True
    if item.key in thirteen.READING_KEYS:
        p.paragraph_format.keep_together=True
        p.paragraph_format.keep_with_next=english or not thirteen.READING_KEYS[item.key]
    if item.key=='M926':
        # Keep the l/r minimal pairs and the final Italian exercise intact.
        p.paragraph_format.keep_together=True
    # Start the pitch examples together and put all twelve phonation drawings
    # on one page of the bilingual proof. Keep the two chart axes with fig 14.9.A.
    if (item.key=='M2659' and (english or not dual)) or (
            dual and english and item.key in ('M2611','M2621','M2626','M2670')):
        p.paragraph_format.page_break_before=True
    if (item.key in ('M923','M2592') and not dual) or (item.key=='M2191' and dual and english) or (
            item.key=='M2382' and (english or not dual)):
        p.paragraph_format.page_break_before=True
    if item.role=='notation':
        # Keep the fourteen editable lines of fig 2.11 together, including
        # examples with doubled delimiters. Keep all symbols at reading size.
        size=10.5 if english else 11
        spacing(p,15 if english else 16,1 if english else 3,
                4 if item.key=='F427' and (english or not dual) else 0,True,True)
    if (item.key=='F416' and dual and english) or (item.key=='M627' and (english or not dual)):
        p.paragraph_format.page_break_before=True
    if dual and english and item.key in ('M552','M709','M712'):
        p.paragraph_format.page_break_before=True
    if item.role=='signature':
        fmt_sig=p.paragraph_format
        fmt_sig.space_before=Pt(8 if item.key=='F188' and (english or not dual) else 0)
        fmt_sig.space_after=Pt(1)
        fmt_sig.keep_with_next=english or item.key!='F192'
        fmt_sig.keep_together=True
        if item.key=='F188':
            height,size=22,15
            fmt_sig.line_spacing=Pt(height)
    if item.role=='item':
        p.paragraph_format.left_indent=Pt(30)
        p.paragraph_format.first_line_indent=Pt(-27 if not english else -19)
        if item.key.startswith('D'):
            p.paragraph_format.left_indent=Pt(74)
            p.paragraph_format.first_line_indent=Pt(-70)
            for stop in (37,74):
                p.paragraph_format.tab_stops.add_tab_stop(Pt(stop))
            p.paragraph_format.keep_together=True
            size=10.5
        if item.key.startswith('M') and 954<=int(item.key[1:])<=1748:
            # One editable hanging paragraph per language; the tab includes
            # room for the alternate symbol at the start of each semi-stop.
            width=100 if 1152<=int(item.key[1:])<=1159 else 63
            size=10.5 if english else 11
            spacing(p,16 if english else 18,1 if english else 4,
                    2 if english or not dual else 0,True,english or bool(item.note or item.images))
            p.paragraph_format.left_indent=Pt(width)
            p.paragraph_format.first_line_indent=Pt(5-width)
            p.paragraph_format.tab_stops.add_tab_stop(Pt(width))
            if int(item.key[1:])%2==0:
                p._p.get_or_add_pPr().append(element('w:shd',fill='F2F7F6'))
    if item.key in ('M1572','M1573','M1574','M1575','M1576'):
        p.paragraph_format.keep_with_next=True
    if item.key=='F182' or (item.key=='F597' and not dual):
        p.paragraph_format.keep_with_next=True
    for i,part in enumerate(pieces):
        text=part.text
        if new and not english and i==0:
            section,text=text.split(' ',1)
            fmt(p.add_run(section+'\u2002'),'Arial',10.5,GREEN,SANS,True)
        if not text:
            continue
        if part.font:
            fmt(p.add_run(text),part.font,size+(.5 if part.token else 0),
                BLUE if part.token else color,bold=part.bold,italic=part.italic,sup=part.sup,sub=part.sub)
        else:
            fmt(p.add_run(text),'Arial' if head or small else TNR,size,color,
                SANS if head or small else SERIF,head)
    bookmark(p,n,('EN_' if english else 'ZH_')+item.mark)
    return p


def chapter_links(doc,items,dual,edition):
    """A short contents page with internal links to the chapter headings."""
    label(doc,'目录',16,BLUE,after=7,before=21,bold=True)
    for item in items:
        if item.role!='title':
            continue
        _,sections,where=edition.groups[item.key]
        p=spacing(doc.add_paragraph(),22,0,8,True,True)
        anchor=element('w:hyperlink',anchor=('EN_' if dual else 'ZH_')+item.mark)
        run=fmt(p.add_run(join(item.zh)),SANS,13,GREEN,SANS,True)
        anchor.append(run._r)
        p._p.append(anchor)
        label(doc,sections+'      /      '+where,9.5,MUTED,after=4,follow=False)
    label(doc,'点目录中的章名可跳到正文。上列 PDF 页序按原卷 FIRST 计算。',9.5,MUTED,
          after=3,before=20,follow=False)
    label(doc,'核对字形时，可在配套离线对读版中打开段落旁的原页。',9.5,MUTED,follow=False)


def language_index(doc,items,dual):
    """Keep the full itinerary on one page, in three vertical columns."""
    sections=[x for x in items if x.role=='section']
    label(doc,'已消亡的语言',18,BLUE,after=2,before=4,bold=True)
    label(doc,'按列从上往下读。点节号或名称可跳到正文。',10,MUTED,after=9)
    table=doc.add_table(rows=28,cols=3)
    table.alignment=WD_TABLE_ALIGNMENT.CENTER
    table.autofit=False
    for col in table.columns:
        col.width=Pt(159)
    for r,row in enumerate(table.rows):
        for c,cell in enumerate(row.cells):
            cell.width=Pt(159)
            if r%2==0:
                cell._tc.get_or_add_tcPr().append(element('w:shd',fill='EDF4F4'))
            x=sections[r+28*c]
            label_id=join(x.zh).split()[0]
            p=spacing(cell.paragraphs[0],19,0,0,True,False)
            link=element('w:hyperlink',anchor=('EN_' if dual else 'ZH_')+x.mark)
            link.append(fmt(p.add_run(label_id+'  '),'Arial',8.5,GREEN,SANS,True)._r)
            link.append(fmt(p.add_run(twenty_two.TOPICS[label_id]),SANS,9.5,BLUE,SANS)._r)
            p._p.append(link)


def greek_table(doc):
    """Two three-column panels share the twenty rows of the original table."""
    title=label(doc,'§22.34　古希腊语　　字母、转写和读音',11,GREEN,bold=True,after=7)
    title.paragraph_format.page_break_before=True
    table=doc.add_table(rows=20,cols=6)
    table.alignment=WD_TABLE_ALIGNMENT.CENTER
    table.autofit=False
    widths=(35,41,159)*2
    for col,width in zip(table.columns,widths,strict=True):
        col.width=Pt(width)
    slots={}
    for r,row in enumerate(table.rows):
        row._tr.get_or_add_trPr().append(element('w:cantSplit'))
        for c,cell in enumerate(row.cells):
            cell.width=Pt(widths[c])
            if r%2==0:
                cell._tc.get_or_add_tcPr().append(element('w:shd',fill='EDF4F4'))
            p=spacing(cell.paragraphs[0],17,0,0,True,r<19)
            if c%3!=2:
                p.alignment=WD_ALIGN_PARAGRAPH.CENTER
            slots[89+r*6+c]=cell
    return slots


def greek_entry(item,slots,dual,n,expected):
    idx=int(item.key[1:])
    r,c=(int(item.src[0][k]) for k in ('table_row','table_column'))
    assert idx==89+(r-1)*6+c-1
    cell=slots[idx]
    both=dual and join(item.en)!=join(item.zh)
    entries=([('EN_',item.en)] if both else [])+[('ZH_',item.zh)]
    for j,(lang,parts) in enumerate(entries):
        p=spacing(cell.add_paragraph(),17,0,0,True,r<20) if j else cell.paragraphs[0]
        for part in parts:
            fmt(p.add_run(part.text),part.font or SERIF,10.5 if c%3==0 else 11.5,
                MUTED if lang=='EN_' else BLUE,ea=None if part.font else SERIF,
                bold=part.bold,italic=part.italic,sup=part.sup,sub=part.sub)
        n+=1
        bookmark(p,n,lang+item.mark)
        expected[lang+item.mark]=join(parts)
    if idx==208 and both:
        # The original English gloss "mid-to-low falling tone" runs over
        # the last two rows. Read both halves before the Chinese gloss.
        first,translation=slots[202].paragraphs
        continuation,last=slots[208].paragraphs
        first._p.addnext(continuation._p)
        last._p.addprevious(translation._p)
        spacing(continuation,17,0,0,True,True)
        spacing(translation,17,0,0,True,False)
    return n


def symbol_table(doc,start,dual):
    title=label(doc,seven.LABELS[start],10,GREEN,bold=True,after=8)
    title.paragraph_format.page_break_before=True
    height,width=seven.GRIDS[start]
    line=16.5 if height==40 else 20 if dual else 16
    table=doc.add_table(rows=height,cols=width)
    table.alignment=WD_TABLE_ALIGNMENT.CENTER
    table.autofit=False
    for col in table.columns:
        col.width=Pt(155)
    slots={}
    for i,row in enumerate(table.rows):
        row._tr.get_or_add_trPr().append(element('w:cantSplit'))
        for j,cell in enumerate(row.cells):
            cell.width=Pt(155)
            if i%2==0:
                cell._tc.get_or_add_tcPr().append(element('w:shd',fill='EDF4F4'))
            p=spacing(cell.paragraphs[0],line,0,0,True,False)
            slots[start+i*width+j]=(p,i+1,j+1)
    return slots


def vowel_table(doc,start):
    """Editable vocabulary, measurements and shared phonetic equivalences."""
    if start==472:
        title=label(doc,eight.LABELS[start],10,GREEN,after=8,bold=True)
        title.paragraph_format.page_break_before=True
    height,width=eight.GRIDS[start]
    widths={472:(233,233),554:(74,76,82,71,79,84),628:(157,157,152)}[start]
    table=doc.add_table(rows=height,cols=width)
    table.alignment=WD_TABLE_ALIGNMENT.CENTER
    table.autofit=False
    for j,column in enumerate(table.columns):
        column.width=Pt(widths[j])
    cells={}
    for i,row in enumerate(table.rows):
        row._tr.get_or_add_trPr().append(element('w:cantSplit'))
        for j,cell in enumerate(row.cells):
            key=start+i*width+j
            cell.width=Pt(widths[j])
            if i%2==0 or (start==554 and i==1):
                cell._tc.get_or_add_tcPr().append(element('w:shd',fill='EDF4F4'))
            cells[key]=(cell,i+1,j+1)
            if key in eight.BLANK:
                spacing(cell.paragraphs[0],10,0)
    return cells


def vowel_entry(item,slots,dual,n,expected):
    idx=int(item.key[1:])
    cell,row,col=slots[idx]
    assert (row,col)==tuple(int(item.src[0][k]) for k in ('table_row','table_column'))
    versions=[('ZH_',item.zh)]
    if dual and join(item.en)!=join(item.zh):
        versions.insert(0,('EN_',item.en))
    metric=554<=idx<=601
    line=14 if metric else (12.25 if dual else 19) if idx<=525 else 17.5
    size=9.25 if metric else 10 if dual and idx<=525 else 11
    for i,(lang,parts) in enumerate(versions):
        p=spacing(cell.add_paragraph() if i else cell.paragraphs[0],line,0,0,True,metric)
        if metric:
            p.alignment=WD_ALIGN_PARAGRAPH.CENTER
        for part in parts:
            fmt(p.add_run(part.text),part.font or SANS,size,
                MUTED if lang=='EN_' else BLUE if part.token else GREEN,
                ea=None if part.font else SANS,bold=part.bold,italic=part.italic,sup=part.sup)
        n+=1
        bookmark(p,n,lang+item.mark)
        expected[lang+item.mark]=join(parts)
    return n


def syllable_table(doc):
    """Figure 12.1 is an editable scale, including its four spanning group headings."""
    grid=doc.add_table(rows=20,cols=2)
    grid.alignment=WD_TABLE_ALIGNMENT.CENTER
    grid.autofit=False
    widths=(249,221)
    for col,width in zip(grid.columns,widths):
        col.width=Pt(width)
    slots={}
    for r,row in enumerate(grid.rows):
        row._tr.get_or_add_trPr().append(element('w:cantSplit'))
        first=2195+2*r
        cells=row.cells
        for cell,width in zip(cells,widths):
            cell.width=Pt(width)
        if first in twelve.HEADERS:
            cells=[cells[0].merge(cells[1])]
        for c,cell in enumerate(cells):
            if first in twelve.HEADERS or r%5 in (2,4):
                fill='DDEDE9' if first in twelve.HEADERS else 'F3F7F7'
                cell._tc.get_or_add_tcPr().append(element('w:shd',fill=fill))
            slots[first+c]=(cell,r+1,c+1)
    return slots


def syllable_entry(item,slots,dual,n,expected):
    idx=int(item.key[1:])
    cell,r,c=slots[idx]
    assert (r,c)==tuple(int(item.src[0][k]) for k in ('table_row','table_column'))
    header=idx in twelve.HEADERS
    versions=[('ZH_',item.zh)]
    if c==2:
        assert join(item.en)==join(item.zh)
    elif dual:
        versions.insert(0,('EN_',item.en))
    for i,(lang,parts) in enumerate(versions):
        en=lang=='EN_'
        p=spacing(cell.add_paragraph() if i else cell.paragraphs[0],
                  (12.5 if en else 16) if dual else 24,0,0,True,idx<2233)
        if c==2 and dual:
            p.paragraph_format.space_before=Pt(6)
        for part in parts:
            fmt(p.add_run(part.text),part.font or SANS,10 if en else 13 if c==2 else 11,
                MUTED if en else GREEN if header else BLUE if c==2 else INK,
                ea=None if part.font else SANS,bold=part.bold or (header and not en),
                italic=part.italic,sup=part.sup,sub=part.sub)
        n+=1
        bookmark(p,n,lang+item.mark)
        expected[lang+item.mark]=join(parts)
    return n


def generic_table(doc,start):
    base,h=eleven.PANELS[start]
    title=eleven.LABELS[base].replace('　　','　·　')+('（续）' if base!=start else '')
    label(doc,title,11,GREEN,after=9,bold=True).paragraph_format.page_break_before=start!=2001
    grid=doc.add_table(rows=h,cols=2)
    grid.autofit=False
    grid.alignment=WD_TABLE_ALIGNMENT.CENTER
    for col in grid.columns:
        col.width=Pt(235)
    slots={}
    for r,row in enumerate(grid.rows):
        row._tr.get_or_add_trPr().append(element('w:cantSplit'))
        for c,cell in enumerate(row.cells):
            idx=start+r*2+c
            cell.width=Pt(235)
            slots[idx]=(cell,(idx-base)//2+1,c+1)
    for idx,(cell,r,c) in slots.items():
        if idx in eleven.CONTINUATIONS:
            continue
        if idx+2 in eleven.CONTINUATIONS:
            cell.merge(slots[idx+2][0])
        if r%2:
            cell._tc.get_or_add_tcPr().append(element('w:shd',fill='EDF4F4'))
    return slots


def generic_entry(item,slots,dual,n,expected):
    cell,r,c=slots[int(item.key[1:])]
    assert (r,c)==tuple(int(item.src[0][k]) for k in ('table_row','table_column'))
    versions=[('ZH_',item.zh)]
    if dual and join(item.zh)!=join(item.en):
        versions.insert(0,('EN_',item.en))
    for i,(lang,parts) in enumerate(versions):
        en=lang=='EN_'
        p=spacing(cell.add_paragraph() if i else cell.paragraphs[0],
                  (12.5 if en else 14) if dual else 21,0,0,True,en)
        if '\t' in join(parts):
            p.paragraph_format.left_indent=Pt(29)
            p.paragraph_format.first_line_indent=Pt(-29)
            p.paragraph_format.tab_stops.add_tab_stop(Pt(29))
        for part in parts:
            fmt(p.add_run(part.text),part.font or SANS,9.5 if en else 11 if part.token else 10.5,
                MUTED if en else BLUE if part.token else INK,ea=None if part.font else SANS,
                bold=part.bold,italic=part.italic,sup=part.sup,sub=part.sub)
        n+=1
        bookmark(p,n,lang+item.mark)
        expected[lang+item.mark]=join(parts)
    return n


def displacement_key(doc,item,n,expected):
    """Enlarged, editable key to the tiny location crosses in §9.5."""
    grid=doc.add_table(rows=3,cols=3)
    grid.alignment=WD_TABLE_ALIGNMENT.CENTER
    grid.autofit=False
    for column in grid.columns:
        column.width=Pt(141)
    for cell,(num,symbol,caption) in zip(grid._cells,nine.icon_key(item),strict=True):
        cell.width=Pt(141)
        cell._tc.get_or_add_tcPr().append(element('w:shd',fill='DCEDE8' if num==1 else 'F1F6F7'))
        p=spacing(cell.paragraphs[0],31,3,2,True,num!=7)
        p.alignment=WD_ALIGN_PARAGRAPH.CENTER
        assert symbol.font==WPS_NAME
        fmt(p.add_run(symbol.text),symbol.font,25,BLUE)
        fmt(p.add_run('  '+caption),SANS,10,GREEN,SANS,bold=num==1)
        n+=1
        key=f'NOTE9_{num}'
        bookmark(p,n,key)
        expected[key]=symbol.text+'  '+caption
    return n


def voice_key(doc,item,n,expected):
    """Editable translation of the 65 labels next to the original diagrams."""
    names=fourteen.names(item.key,rows)
    grid=doc.add_table(rows=11,cols=3)
    grid.alignment=WD_TABLE_ALIGNMENT.CENTER
    grid.autofit=False
    for column in grid.columns:
        column.width=Pt(152)
    for idx,cell in enumerate(grid._cells):
        cell.width=Pt(152)
        if idx//3%2==0:
            cell._tc.get_or_add_tcPr().append(element('w:shd',fill='EDF4F4'))
        p=spacing(cell.paragraphs[0],14,0,0,True,idx<30)
        if idx>=len(names):
            continue
        row=names[idx]
        num=row['编号']
        text=row['中文']
        fmt(p.add_run(num.rjust(2)+'  '),'Arial',9,GREEN,bold=True)
        fmt(p.add_run(text),SANS,9.5,INK,SANS)
        n+=1
        mark='VOICE14_'+num
        bookmark(p,n,mark)
        expected[mark]=num.rjust(2)+'  '+text
    return n


def make_doc(items,dual,edition=SAMPLE):
    doc=start()
    page_setup(doc,dual,edition)
    label(doc,'Natural Phonetics & Tonetics',22,BLUE,after=1,bold=True)
    label(doc,('中英对读  ·  ' if dual else '中文试译  ·  ')+edition.name,13,bold=True,after=6)
    label(doc,edition.intro,9.5,MUTED,after=10)
    if edition==TWENTY_SECOND:
        language_index(doc,items,dual)
    if edition in COLLECTIONS:
        chapter_links(doc,items,dual,edition)
    expected={}
    photos=[]
    n=0
    notation_note=None
    def reading_note(text):
        note=label(doc,'译注　'+text,9,MUTED,after=8,before=1,follow=False)
        note.paragraph_format.left_indent=Pt(10)
        note.paragraph_format.right_indent=Pt(10)
        return note
    for item in items:
        generic=edition==ELEVENTH and item.role=='cell'
        if generic:
            idx=int(item.key[1:])
            if idx in eleven.PANELS:
                slots=generic_table(doc,idx)
            n=generic_entry(item,slots,dual,n,expected)
            if not item.images:
                continue
        elif item.role=='cell':
            idx=int(item.key[1:])
            if edition==TWENTY_SECOND:
                if idx==89:
                    slots=greek_table(doc)
                n=greek_entry(item,slots,dual,n,expected)
                continue
            if edition==TWELFTH:
                if idx==2195:
                    slots=syllable_table(doc)
                n=syllable_entry(item,slots,dual,n,expected)
                if idx==2234:
                    reading_note(notation_note['译注'])
                continue
            if edition==EIGHTH:
                if idx in eight.GRIDS:
                    slots=vowel_table(doc,idx)
                n=vowel_entry(item,slots,dual,n,expected)
                if idx==601:
                    reading_note(notation_note['译注'])
                continue
            if idx in seven.GRIDS:
                slots=symbol_table(doc,idx,dual)
            p,row,col=slots[idx]
            assert (row,col)==tuple(int(item.src[0][k]) for k in ('table_row','table_column'))
            assert join(item.en)==join(item.zh)
            for part in item.zh:
                fmt(p.add_run(part.text),part.font,11,BLUE,bold=part.bold,italic=part.italic,sup=part.sup)
            n+=1
            bookmark(p,n,'ZH_'+item.mark)
            expected['ZH_'+item.mark]=join(item.zh)
            continue
        if item.key in edition.groups:
            group,sections,where=edition.groups[item.key]
            lead=label(doc,sections+'     /     '+where,9,GREEN,bold=True,after=2)
            if item.key!=items[0].key or edition in COLLECTIONS or edition==TWENTY_SECOND:
                lead.paragraph_format.page_break_before=True
            if item.key=='D294':
                label(doc,'22　汉语的三个历史阶段（选段）',17,BLUE,bold=True,style='Heading 1')
                label(doc,'译注　'+NOTE,9.5,MUTED,after=9)
        if item.key=='M939':
            # Put the two caption lines on the same page as the first plate.
            caption_at=len(doc.paragraphs)
        for english in ([] if generic else [True,False] if dual else [False]):
            n+=1
            p=paragraph(doc,item,english,dual,n)
            if not english and item.note and item.key in FIRST_NOTE_KEYS:
                p.paragraph_format.keep_with_next=True
            if edition==TWENTY_SECOND:
                # Keep the paragraph introducing a chart together in both languages.
                p.paragraph_format.keep_together=True
                if not english and item.key in ('D13','D19','D22','D62','D224','D256','D266','D280'):
                    p.paragraph_format.keep_with_next=True
            if (item.key=='M943' or (edition==SAMPLE and item.key=='D296' and dual)) and (english or not dual):
                p.paragraph_format.page_break_before=True
            parts=item.en if english else item.zh
            expected[('EN_' if english else 'ZH_')+item.mark]=join(parts)
        if item.key=='M939':
            doc.paragraphs[caption_at].paragraph_format.page_break_before=True
        if item.key in ('M1999','M2194') or item.key in fourteen.CHARTS:
            doc.paragraphs[-2 if dual else -1].paragraph_format.page_break_before=True
        for index,(mark,data,w,h) in enumerate(item.images):
            n+=1
            p=doc.add_paragraph()
            p.alignment=WD_ALIGN_PARAGRAPH.CENTER
            f=p.paragraph_format
            f.space_before=Pt(1)
            f.space_after=Pt(4)
            f.line_spacing=1.0
            f.keep_together=True
            ornament=mark in ORNAMENT_MARKS
            f.keep_with_next=(bool(item.figure) and not ornament) or (item.key=='D296' and index==0)
            if item.key=='M939' and index:
                f.page_break_before=True
                f.keep_with_next=False
            max_h=598 if item.key=='M939' and not index else 660
            if item.key in ('M9','M73','M442','M533'):
                max_h=555
            if edition==TWENTY_SECOND:
                f.keep_with_next=index+1<len(item.images)
                if dual:
                    max_h=twenty_two.image_height(item.key,index,max_h)
            if edition==SAMPLE and dual and item.key in ('D296','D299'):
                max_h={'D296':[90,118],'D299':[197]}[item.key][index]
            if item.key=='M2661' and dual:
                max_h=125
            if item.key in fourteen.CHARTS:
                max_h=438 if dual else 455
            width=min(w,470,w*max_h/h)
            pic=p.add_run().add_picture(BytesIO(data),width=Pt(width))
            pic._inline.docPr.set('descr',('页末花饰' if ornament or index and item.key in ('M720','M739') else
                twenty_two.label(item.key) if edition==TWENTY_SECOND else
                '中间发声类型的喉部图' if item.key=='M1577' else
                item.figure['图题'] if item.figure else
                '图 10.1　辅音音素表（第 '+str(index+1)+' 部分）'
                if item.key=='M939' else join(item.zh).split(' ')[0]+' 音系图')+' · '+mark)
            bookmark(p,n,'FIG_'+mark)
            photos.append((mark,data))
            if edition in (TENTH,THIRTEENTH) and item.figure and not index:
                caption_note=reading_note(item.figure['译注'])
                if any(m in ORNAMENT_MARKS for m,*_ in item.images):
                    caption_note.paragraph_format.keep_with_next=True
        if item.figure and item.images and edition not in (TENTH,THIRTEENTH):
            caption_note=reading_note(item.figure['译注'])
            if item.key in fourteen.CHARTS:
                caption_note.paragraph_format.keep_with_next=True
                n=voice_key(doc,item,n,expected)
        if item.note:
            note=reading_note(item.note)
            if item.key in ('M1572','M1902') or (edition==TWENTY_SECOND and item.key in ('D13','D266')):
                note.paragraph_format.keep_with_next=True
            if item.key=='M777':
                note.paragraph_format.keep_with_next=True
                n=displacement_key(doc,item,n,expected)
        if item.key in ('F416','M553','M2194'):
            notation_note=item.figure
        if item.key=='F430':
            assert notation_note
            reading_note(notation_note['译注'])
    target=WORK/(edition.stem+('-EN' if dual else '')+'.docx')
    embed(doc,target,WPS_FONT,WPS_NAME)
    apply_docx(target,target)
    check=Document(target)
    seen=[]
    for p in body_paragraphs(check):
        marks=p._p.xpath('.//w:bookmarkStart/@w:name')
        if not marks:
            continue
        mark,=marks
        if mark.startswith('FIG_'):
            rid,=p._p.xpath('.//a:blip/@r:embed')
            seen.append((mark[4:],check.part.related_parts[rid].blob))
        else:
            assert p.text.replace('\u2002',' ')==expected.pop(mark),mark
    assert not expected and seen==photos
    if edition==TWENTY_SECOND:
        anchors=[('EN_' if dual else 'ZH_')+x.mark for x in items if x.role=='section']
        assert check.element.body.xpath('.//w:hyperlink/@w:anchor')==[
            anchors[r+28*c] for r in range(28) for c in range(3)]
    if edition in COLLECTIONS:
        assert check.element.body.xpath('.//w:hyperlink/@w:anchor')==[
            ('EN_' if dual else 'ZH_')+x.mark for x in items if x.role=='title']
    assert len(contents(target)[1])==n
    print(target.name,n,'bookmarks, text, plates and embedded font verified')


if __name__=='__main__':
    edition=select_edition()
    material=build(edition)
    for bilingual in (False,True):
        make_doc(material,bilingual,edition)

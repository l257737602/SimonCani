"""MAIN chapter 11 and the two-column key to generic symbols on pp. 216–217."""
import re
from dataclasses import replace

CAPTIONS=(1863,1885,1894,1900,1910,1919,1928,1940,1965,1976,1986,1999)
ORNAMENT_MARKS={'MAIN_155_404','MAIN_167_0'}
PLATES={i:[i+1] for i in CAPTIONS}
PLATES.update({1912:[1913],2160:[2162]})
GRIDS={2001:(43,2),2088:(37,2)}
LABELS={2001:'通用符号　　元音、辅音和构音方式',2088:'通用符号　　音段、韵律和转写'}
CONTINUATIONS={2041,2049,2121,2131,2134,2139,2140,2145,2157,2161}
CELLS={i for start,(h,w) in GRIDS.items() for i in range(start,start+h*w)}-CONTINUATIONS
PICTURES={p for group in PLATES.values() for p in group}
ORDER=[i for i in range(1844,2163) if i not in PICTURES|CONTINUATIONS and i!=2087]
assert len(PICTURES)==14 and len(ORDER)==294 and len(CELLS)==150
NOTES=(1846,1858,1865,1881,1888,1898,1902,1917,1936,1942,1957,1969,1989,1995,1998)
# Split each original page into two panels to leave room for both languages.
PANELS={2001:(2001,19),2039:(2001,24),2088:(2088,19),2126:(2088,18)}

PRIVATE=r'[\ue000-\uf8ff\U000f0000-\U0010fffd]'
SPECIAL={
    1850:'shí/sh'+PRIVATE,1858:'p, b, m',1865:r'(?<=with )a(?= =)|ᵇ',1868:'m'+PRIVATE,
    1881:r'\[\[[^]]+\]\]',1905:'pa'+PRIVATE+'kh?',1907:PRIVATE+'etta',
    1922:PRIVATE+'asà',1930:PRIVATE+'aràà|'+PRIVATE+'afà|'+PRIVATE+'{2}c',
    1942:PRIVATE+'hosa',1954:'ux'+PRIVATE+'mù|xh'+PRIVATE+'mà',
    1967:PRIVATE+r'\[[^]]+\]'+PRIVATE,1969:'noribak'+PRIVATE+'ki’u’',
    1985:PRIVATE+r'{2}(?: \[[^]]+\])?'+PRIVATE,1992:'sh'+PRIVATE+'/sh'+PRIVATE,
}


def rejoin(src,en,tail,more,reverse):
    """Rejoin an English definition split across two rows in the same column.

    Keep each source bookmark and its own character offsets. Only the trailing
    layout hyphen or interword space at the *end* of the first row changes.
    """
    assert len(src)==len(tail)==1 and tail[0]['table_column']==src[0]['table_column']
    assert int(tail[0]['table_row'])==int(src[0]['table_row'])+1
    assert ''.join(p.text for p in more).translate(reverse)==tail[0]['text']
    def adjust(t):
        return t[:-1] if t.endswith('-') else t+' '
    first=dict(src[0],text=adjust(src[0]['text']))
    return [first,*tail], [*en[:-1],replace(en[-1],text=adjust(en[-1].text)),*more]


def ranges(i,text):
    """Keep symbols and their baseline shifts from the aligned Word source."""
    if i in CELLS:
        if '\t' in text:
            k=text.index('\t')
            yield 0,k
            if i in (2003,2035):
                yield text.index('≡'),len(text)-1
            elif i in (2046,2123,2125,2127,2129,2133,2135,2141):
                yield text.index('(',k),text.index(')',k)+1
            elif i in (2108,2110):
                yield text.index('– ')+2,len(text)
            elif i in (2116,2118):
                yield k+1,len(text)
            elif i==2039:
                yield text.index('['),len(text)
            elif i==2138:
                yield text.index('ˈ'),len(text)-1
        return
    pat=r'\[+[^\[\]]*\]+|(?<![\w\]])//?[^/]+?//?|'+PRIVATE+'+'
    if i in SPECIAL:
        pat=SPECIAL[i]+'|'+pat
    for m in re.finditer(pat,text):
        if not (i==1969 and m[0].endswith('11.5]')) and m[0] not in ('[em]','[post]','[slit]'):
            yield m.span()


TOPICS=dict(zip([f'11.{i}' for i in range(1,17)]+[f'11.17.{i}' for i in (1,2,3)]+
                [f'11.{i}' for i in range(18,23)],(
    '强辅音音素|协同构音|发音动作的调整|自动调整与转写|变异|塞音的除阻|鼻腔除阻和边音除阻|'
    '预鼻化|送气与发声类型|非肺气流辅音|挤喉音|内爆音|吸着音的构音|吸着音的表意用法|'
    '区别词义的吸着音|吸着音的除阻|元音音素的鼻化|鼻化的听辨与检验|闭唇检验|'
    '元音音素的清化|非重读音节里的元音音素|歌唱中的元音音素|所谓的卷舌元音|通用符号'
).split('|'),strict=True))

"""The 2015 Natural Tonetics title page and chapter 12 of MAIN."""
import re

CAPTIONS=(2194,2273,2290,2319,2324,2348,2351)
PLATES={i:[i+1] for i in CAPTIONS[1:]}
PLATES.update({2166:[2167],2171:[2172],2386:[2387]})
ORNAMENT_MARKS={'MAIN_168_157','MAIN_168_269','MAIN_193_29'}
PICTURES={v for ids in PLATES.values() for v in ids}
GRIDS={2195:(20,2)}
LABELS={2195:'音节性等级　　四组例音，按原书自上而下排列'}
HEADERS={2195,2205,2215,2225}
BLANK={i+1 for i in HEADERS}
CELLS=set(range(2195,2235))-BLANK
ORDER=[i for i in range(2163,2388) if i not in PICTURES|BLANK]
assert len(ORDER)==212 and len(CELLS)==36
NOTES=(2187,2236,2245,2250,2265,2271,2284,2293,2294,2305,2315,2321,2322,2345,2347,2355,2367,2371,2382)
PRIVATE=r'[\ue000-\uf8ff\U000f0000-\U0010fffd]'
EG='\U000f0343'  # Original single-glyph abbreviation, translated as 如.
SPECIAL={
    2236:'P'+PRIVATE+'tr',2246:'t'+PRIVATE+'ss'+PRIVATE,2251:'sk'+PRIVATE+'lmskt',
    2261:'y'+PRIVATE,2265:PRIVATE+'∕₁₀₀₀?',2267:'paa?'+PRIVATE+'u|s?'+PRIVATE+'at’',
    2270:'μόρα',
    2322:r'\[[^\[\]]+?/',2345:'δύναμις '+PRIVATE+'d'+PRIVATE+'namis'+PRIVATE,
    2367:'pr'+PRIVATE+'sentia|in scr'+PRIVATE+'b'+PRIVATE+'|viz'+PRIVATE+'{2} bil'+PRIVATE+'{2} tē',
    2332:'D'+PRIVATE+'PI',2368:r'\*/[^/]+/',2371:r'\[[^\[\]]+?/',
}


def ranges(i,text):
    """Retain each example, including raised letters and the original brackets."""
    pattern=r'\[+(?!as the present)[^\[\]]*\]+|(?<![\w\]&])//?[^/]+?//?|'+PRIVATE+'+'
    if i in SPECIAL:
        pattern=SPECIAL[i]+'|'+pattern
    for m in re.finditer(pattern,text):
        if m[0] in ('[central, lateral, trill, or nasal]','[em]',EG):
            continue
        if m[0].endswith('gliding tones]') or m[0].startswith('[treated in'):
            continue
        yield m.span()


TOPICS=dict(zip([f'12.{i}' for i in range(1,28)],(
    '音节和节奏群|音节中的动作|听觉和构音|音节性等级|等级次序的例外|音节核和音节边缘|'
    '语音音节的划分|不同语言的分音节实例|音节结构|词首和词尾的辅音串|连读时的音节分界|'
    '语音转写的最小单位|音长的计量|音长与重叠|音高和平调|滑调和复合调|熟悉自己的音域|录音和听辨|'
    '音高练习|画音调图|重音的强弱|重音的位置|重音图|词重音|复合词的重音|句重音|习语的重音'
).split('|'),strict=True))

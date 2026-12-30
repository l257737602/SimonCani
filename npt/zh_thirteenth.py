"""Natural Tonetics, chapter 13. Keep the original tuning and pause symbols."""
import re

CAPTIONS=(2410,2430,2436,2457,2470,2527,2529,2537,2560,2594,2599)
PLATES={i:[i+1] for i in CAPTIONS}
PLATES[2599].append(2601)
ORNAMENT_MARKS={'MAIN_217_0'}
PICTURES={i for group in PLATES.values() for i in group}
ORDER=[i for i in range(2388,2602) if i not in PICTURES]
assert len(ORDER)==202
PRIVATE=r'[\ue000-\uf8ff\U000f0000-\U0010fffd]'
EG='\U000f0343'
SPECIAL={
    2476:r'I’m terribly busy.+?don’t be cross',
    2486:r'Ahmet, Ankara’dad.r',
    2497:r'\*When will they buy a new computer\?',
    2499:r'What’s your name.\?',
    2533:r'First of all .+?properly called',
    2536:r'First of all .+?properly called',
    2544:r'let’s give an example.+?X, Y, Z',
    2556:r'\U000f0bf0[^;]+',
    2557:r'\U000f0bf0.+?Film Festival',
    2558:r'\U000f0bf0.+?promised…|…they decided.+?\U000f0bf1.+?promised…',
    2562:r'\U000f018d.+?\U000f0191',
    2563:r'\U000f018d.+?\U000f0191',
    2564:r'\U000f03e7child-like’',
    2580:r'Who wrote .+?Juliet’\?',
}
PROSE={'[in the following examples]','[raised]','[total]','[and in those of the 12 languages of HPr]',EG}


def ranges(i,text):
    pattern=r'\*?\[+[^\[\]]*\]+|(?<![\w\]&])/[^/]+?/|'+PRIVATE+'+'
    if i in SPECIAL:
        pattern=SPECIAL[i]+'|'+pattern
    for m in re.finditer(pattern,text):
        if m[0] not in PROSE:
            yield m.span()


NOTES=(2392,2404,2406,2414,2428,2434,2442,2450,2463,2468,2475,2483,2488,2497,2509,2512,2524,2535,2542,2558,2563,2580,2591,2593)
SECTIONS=[str(i) for i in range(1,23)]+['23.1','23.2','23.3']+[str(i) for i in range(24,35)]
TOPICS=dict(zip([f'13.{i}' for i in SECTIONS],(
    '音节的突出度|节奏的形成|节奏群|停顿和停顿群|音高和语调群|段落和语篇|语速|语调群的构成|'
    '前调段和调段|语调和交际目的|十四个音节的语调群|四种前调段|四种调段|一句话怎样分段|'
    '调段的交际功能|是非问句|句内调段的减弱|特指问句|追问和念书腔|反问和礼貌询问|'
    '调段的减弱和加强|句中突出的位置|悬置调段的用法|话外之意和话轮|上扬的调尾|'
    '插入语和引语|念书腔问句|课堂举例和实际提问|交谈、讲述和照本宣读|电视新闻|'
    '交际角色和日常问候|小学生腔|选择调段的依据|比较不同语言的语调|基本格局|声调语言的语调'
).split('|'),strict=True))
# Keep the prompt with all three readings.
READINGS=((2549,2550,2551,2552),(2566,2567,2568,2569))
READING_KEYS={f'M{i}':i==group[-1] for group in READINGS for i in group}

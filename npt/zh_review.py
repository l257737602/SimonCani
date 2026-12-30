"""Offline parallel reader. Include the original printed pages, never their copy text."""
import re
from functools import lru_cache
from base64 import b64encode
from html import escape
from io import BytesIO
from itertools import groupby
from pathlib import Path

import pypdfium2 as pf
from lxml import html

from reading import printed_page
from zh_font import webfont, coverage
from transcribe import PDFS
from zh_book import (build, seven, SEVENTH, eight, EIGHTH, nine, NINTH, ten, TENTH, eleven, ELEVENTH,
                     twelve, TWELFTH, thirteen, THIRTEENTH, fourteen, FOURTEENTH, ORNAMENT_MARKS, MAIN_EDITIONS,
                     twenty_two, TWENTY_SECOND, save_table, STEM, NOTE, WORK, WPS_FONT, WPS_NAME, TERMS, SAMPLE,
                     rows, join, unalias, select_edition)

TEMPLATE=Path(__file__).with_name('zh-review.template.html')
B64=lambda raw:b64encode(raw).decode('ascii')
TOPICS={
    '0.1':'拼写和发音','0.2':'个人口音','0.3':'本书的由来','0.4':'听见与用心听',
    '0.5':'小学里的语音教学','0.6':'音位转写入门','0.7':'自然语音学与图示',
    '0.8':'SimonCani 与键盘','0.9':'致谢及版本说明','0.10':'对研究方法的批评',
    '0.11':'五项研究倡议','1.1':'正字法','1.2':'拼写与读音举例','1.3':'跨语言音位转写',
    '1.4':'条件音素与跨口音转写','1.5':'声音、音素和音位','1.6':'转写的层次',
    '1.7':'重音、音高与声调','1.8':'手册的编排','1.9':'语音概览',
    '1.10':'语言范围与构拟','1.11':'应用与中性发音','1.12':'口音和方言',
    '1.13':'舌根前伸与起声时间','1.14':'等时性与元音和谐','1.15':'鼻化与音调图',
    '1.16':'双元音和音节','1.17':'易混的术语','1.18':'以构音命名','1.19':'修订音标',
    '2.1':'从拼写还是从声音出发','2.2':'听辨、模仿与动觉','2.3':'怎样选择音标',
    '2.4':'语音系统的内部一致性','2.5':'不同语言里的 i','2.6':'德语和英语的元音时长',
    '2.7':'辨认自己的口音','2.8':'怎样读口腔剖面图','2.9':'元音图里的点和格',
    '2.10':'变体标记和双元音轨迹','2.11':'双元音的分类','2.12':'元音图的边界',
    '2.13':'辅音的构音标记','2.14':'塞狭音和非肺气流辅音','2.15':'清浊的表示方法',
    '2.16':'腭位、舌背、唇形和喉部','2.17':'怎样读音调图','2.18':'转写的层面',
    '2.19':'括号与转写方式','2.20':'手写音标和近形字',
    '3.1.1':'语言的两层切分','3.1.2':'听、说、读、写','3.1.3':'语音学的分支',
    '3.1.4':'从声音里听出什么','3.1.5':'在国外生活与发音',
    '3.2.1':'语音干扰的四种形式','3.2.2':'第一关 · 听辨','3.2.3':'无意义词听写',
    '3.2.4':'第二关 · 发出新音','3.2.5':'辨别和控制口音','3.2.6':'第三关 · 音的分布',
    '3.2.7':'第四关 · 连贯说话','3.2.8':'第五关 · 书写','3.2.9':'什么时候学拼写',
    '3.2.10':'转写和拼写的先后','3.2.11':'从发音到表情和手势',
    '4.1.1':'张口观察','4.1.2':'剖面图与动觉','4.1.3':'固定的构音器官',
    '4.1.4':'活动的构音器官','4.1.5':'舌与腭的分区','4.1.6':'构音部位与协同构音',
    '4.1.7.1':'声襞与清浊','4.1.7.2':'声门姿态和混合发声','4.1.8':'嘎裂声、假声与气声',
    '4.1.9':'喉塞音与清浊音','4.1.10':'听辨清浊的练习','4.1.11':'耳语和弱式发声',
    '4.1.12':'音高的变化','4.2.1':'五个共鸣腔','4.2.2':'咽腔、口腔和唇腔',
    '4.2.3':'声道和鼻腔','4.2.4':'中性、展唇与前突','4.2.5':'圆唇与双唇化',
    '5.1':'元音、辅音和两种音素','5.2':'元音音素的构音条件','5.3':'双元音和音节核',
    '5.4':'气流受阻与辅音音素','5.5':'近音与高元音音素','5.6':'比较舌位与动程',
    '5.7':'静息姿态和用手拢音',
    '6.0':'从基本范畴入手','6.1.1':'舌位和元音图','6.1.2':'圆唇、音长和双元音',
    '6.1.3':'浊声和浊辅音','6.1.4':'清辅音与辅音重叠','6.2.1':'怎样读辅音表',
    '6.2.2':'从双唇到齿龈','6.2.3':'龈后和龈后硬腭','6.2.4':'从硬腭到喉',
    '6.3.0':'构音方式概览','6.3.1':'鼻音','6.3.2':'塞音','6.3.3':'狭音',
    '6.3.4':'塞狭音','6.3.5':'近音','6.3.6':'颤音','6.3.7':'边音',
    '6.4.1':'音段的时长','6.4.2':'词重音','6.4.3':'句重音和焦点',
    '6.4.4':'约鲁巴语和汉语的声调','6.4.5.1':'语调位及其前段','6.4.5.2':'语调群和词界',
    '6.4.5.3':'从字母的高低读语调','6.4.5.4':'问句的语调',
}

TOPICS.update({f'7.{n}':topic for n,topic in enumerate((
    '官方用表及其沿革','怎样读辅音表','塞擦音、音串和连结弧','三个构音部位的分界','塞音和鼻音',
    '从双唇到声门的狭音','近音与两种英语的 r','主表以外的符号','非肺气流辅音','元音梯形图和符号字形',
    '理论上的元音空间','官方元音符号的音值','各语言的元音例词','韵律标记与附加符号','国际音标的使用范围',
    '拼写习惯与标音体系','附加符号的用途','单一符号和音值差别','重新编排官方用表','对照两套元音表',
    '狭音与近音','主表以外的辅音和清浊','怎样看待官方用表','符号的增补与连结弧','挤喉音等的标法',
    '附加符号概说','音段附加符号','重音、时长与分界','平调、曲折调与升降阶','官方用表与实际构音',
    '地方性音标与汉语舌尖元音','音标与大小写','从其他写法查国际音标','从国际音标查其他写法','意大利语言地图集',
    '元音附加符号','地图集的辅音标法','用图和实例说明音值','音值不同的形近符号','普通字母、空格与连字',
    '希腊字母、西里尔字母与字形','字体混排','音标表版本与误印','专业知识与阅读范围','实体化与国际音标化',
    '塞狭音的构音和时长'))})


TOPICS.update({f'8.{n}':topic for n,topic in enumerate((
    '音素、音位与字位','从母语出发','元音音素与辅音音素','开度与六级舌位','舌背中部的活动范围',
    '元音图的分格与编号','其他分类法','听觉等距','基本元音与典范音值','元音图的表示方法',
    '格内位置的改变','口腔剖面与唇形','五元音及其变体','圆唇与不圆唇符号','小型大写字母',
    '央区的符号','增补不圆唇符号（一）','增补不圆唇符号（二）','增补圆唇符号（一）','增补圆唇符号（二）',
    '52 个元音音素及例词','从熟悉的元音入手','无声内省','舌位和唇形练习','元音的测量',
    '双元音算几个音位','英语的双元音','三元音与德语的双元音','中间音值的符号','两套符号的对应关系',
    '舌背移动和唇化程度','中间音值的补充符号','小舌咽化','汉语官话中的边化','荷兰语中的唇齿化',
    None,'元音音素的腭位图','男声、女声与童声','五种不当做法'),1) if topic})
# The two printed 8.38 entries need distinct navigation targets.
TOPICS['M737']='半软腭化元音音素'

TOPICS.update({f'9.{n}':topic for n,topic in enumerate((
    '方式、部位与发声类型','用图比较辅音','构音器官的活动与靠拢','机械式与电子式人工腭',
    '位移符号和九种图标','唇形、舌面、腭位和舌尖动作','从基本音到相邻的构音',
    '鼻音与协同构音','舌叶鼻音、半鼻音和清鼻音','从双唇到龈后的塞音','舌背到喉的塞音',
    '舌面成沟与缝隙型狭音','有沟狭音及其变体','半狭音、狭颤音和狭边音',
    '塞狭音的时长与重叠','合写和分写','缝隙型与有沟塞狭音','塞半狭音与半塞狭音',
    '近音、半近音和五档舌位','边化近音','颤音','轻击音和闪音','边音与半边音',
    '怎样记住符号','鼻音符号的尾巴','塞音符号的字形','狭音和例词','从狭音移入近音的五个音',
    '狭边音与旧符号','近音、颤音与英语的 r','四个边近音','软腭、近音与边音练习',
    '颤音练习及 l、r 的区别'),1)})


@lru_cache(maxsize=1)
def chapter_22_pages():
    pages={}
    for row in rows(WORK/'NPT-22.tsv'):
        key=int(row['pdf_page'])
        location=int(row['source_doc']),int(row['source_page'])
        assert pages.setdefault(key,location)==location
    return pages


def page_for(mark):
    # Drawings without text use a figure identifier, e.g. FIRST_72_fig5_2.
    v,p,_=mark.split('_',2)
    page=int(p)
    if v=='DL22':
        return chapter_22_pages()[page]
    return {'FIRST':0,'MAIN':1}[v],page


def source(pages,mark,volume):
    d,p=page_for(mark)
    address=f'{d}-{p}'
    if address not in pages:
        with pf.PdfDocument(PDFS[d]) as doc, BytesIO() as data:
            doc[p-1].render(scale=2.3).to_pil().save(data,format='PNG')
            pages[address]=B64(data.getvalue())
    link='NPT-'+STEM[volume]+'.html#'+mark
    label=f'原页 {p}' if volume!='D' else f'原书 {438+int(mark.split("_")[1])} 页'
    return (f'<button type="button" data-page="{address}" data-ref="{mark}" data-url="{link}" '
            f'title="查看原页 · {mark}">{label}</button>')


def form_view(items,edition):
    if edition in (THIRTEENTH,FOURTEENTH):
        assert not any(c in join(x.en) for x in items for c in seven.FORMS)
        return {},''
    sources=None
    if edition==TWENTY_SECOND:
        sources=chapter_22_pages()
        evidence,positions,examples=seven.variant_evidence(
            items,WORK,expected={670:8,382:7,653:5,492:2},sources=sources)
        forms=seven.FORMS
    elif edition==SEVENTH:
        evidence,positions,examples=seven.variant_evidence(items,WORK)
        forms=seven.FORMS
    elif edition==TWELFTH:
        evidence,positions,examples=seven.variant_evidence(items,WORK,(168,193),{670:1,653:2})
        forms={c:seven.FORMS[c] for c in 'ɟɣ'}
    elif edition==ELEVENTH:
        evidence,positions,examples=seven.variant_evidence(items,WORK,(146,167),{670:1,653:1})
        forms={c:seven.FORMS[c] for c in 'ɟɣ'}
    elif edition==TENTH:
        evidence,positions,examples=ten.variant_evidence(items,WORK,unalias(),rows)
        forms=seven.FORMS
    elif edition==NINTH:
        evidence,positions,examples=seven.variant_evidence(items,WORK,(68,90),{670:7,492:7,653:7})
        forms={c:seven.FORMS[c] for c in 'ɟʝɣ'}
    else:
        evidence,positions,examples=eight.variant_evidence(items,WORK,unalias())
        forms={'ɤ':seven.FORMS['ɤ']}
    save_table(WORK/'qa'/(edition.stem+'-variants.tsv'),positions)
    # The reference designs always come from page 28 of MAIN, even when
    # the selected context is on page 28 of the separate chapter 22 volume.
    reference=seven.variant_evidence([],WORK,(28,28),{})[2] if sources else examples
    images=dict(seven.reference_forms(reference,forms))
    panels=[]
    for c,pair in forms.items():
        cards=[]
        for sid,seq,_ in pair:
            cards.append(f'<div data-design="{sid}"><img src="data:image/png;base64,{B64(images[sid])}" '
                         f'alt="原页字形 {sid}"><br>字形 {sid}<br><strong>本处用字</strong></div>')
        panels.append(f'<div class="forms" hidden><h2>原印字形　<span class="npt">{c}</span>　U+{ord(c):04X}</h2>'
                      f'<div class="designs">{"".join(cards)}</div></div>')
    strips=''.join(f'<img hidden id="strip-{key}" alt="该符号在本处原页的上下文" '
                   f'src="data:image/png;base64,{B64(data)}">' for key,data in seven.context_strips(evidence,examples,len(positions)-1,sources))
    dialog=('<dialog id="forms" aria-label="对照原印字形"><div class="dialogbar">'
            '<span id="formLocation"></span><button id="closeForms" autofocus>关闭</button></div>'
            +f'<div class="strip">{strips}</div>'+''.join(panels)
            +'<p>上方框出本处原字。下方两种印法放大自原书第 108 页 §7.40。两种印法的基字相同。遇到附加符号，请对照上方原页。</p></dialog>')
    return evidence,dialog


def typeset(parts,forms=(),icons=None,page_label=printed_page):
    sequence=iter(forms)
    variants='|'.join(map(re.escape,sorted({c for c,*_ in forms},key=len,reverse=True)))
    def variant(m):
        c,sid,page,seq=next(sequence)
        assert m[0]==c
        label=next(base for base,pair in seven.FORMS.items() if any(k==sid for k,*_ in pair))
        return (f'<span class="varform" role="button" tabindex="0" data-sid="{sid}" data-place="{page}-{seq}" '
                f'data-print="{page_label(page)}" '
                f'title="查看 {label} 的两种印法" aria-label="查看 {label} 的两种印法">{c}</span>')
    out=[]
    for token,pieces in groupby(parts,lambda p:p.token):
        if icons:
            pieces=list(pieces)
        buf=[]
        for p in pieces:
            body=escape(p.text)
            if forms:
                body=re.sub(variants,variant,body)
            if icons and not token:
                # The English runs can contain several icons and prose together.
                for symbol,num in icons.items():
                    body=body.replace(symbol,f'<span data-icon="{num}">{symbol}</span>')
            if p.italic:
                body='<i>'+body+'</i>'
            if p.bold:
                body='<b>'+body+'</b>'
            if p.sup:
                body='<sup>'+body+'</sup>'
            elif p.sub:
                body='<sub>'+body+'</sub>'
            if p.font==WPS_NAME:
                body='<span class="npt">'+body+'</span>'
            elif p.font=='Segoe UI Symbol':
                body='<span class="zero">'+body+'</span>'
            buf.append(body)
        frag=''.join(buf)
        if token:
            icon=icons.get(join(pieces)) if icons else None
            attr=f' data-icon="{icon}"' if icon else ''
            frag=f'<span class="phon" data-group="{token}"{attr}>{frag}</span>'
        out.append(frag)
    assert next(sequence,None) is None
    return ''.join(out)


def diagram_button(ref):
    number,entry=ref['number'],ref['entry']
    if number:
        label='图中 '+number
        source='清单 '+entry if entry else '段内例音'
        title=f'§{ref["section"]}　{source}　→　图 {ref["figure"]}　第 {number} 项'
    else:
        label='共用图'
        title='§10.6.5.2　五项共用的喉部图'
    return (f'<button type="button" data-go="{ref["mark"]}" data-box="{ref["box"]}" '
            f'data-entry="{entry}" data-number="{number}" title="{title}" '
            f'aria-label="{title}" aria-haspopup="dialog">{label}</button>')


def question_pairs(given,whole):
    """Pair the two printed readings without re-keying any phonetic signs."""
    prompts=re.findall(r'([A-Z][A-Za-z ]+\?)“([^”]+)”',join(given.zh))
    assert len(prompts)==len(given.spans)==len(whole.spans)==5
    assert [s for s,_ in prompts]==re.findall(r'[A-Z][A-Za-z ]+\?',join(whole.zh))
    parts=['<details class="readings" id="questions13"><summary>逐句对照　§13.16 和 §13.17 的五个问句</summary>',
           '<p>先看第一句。把疑问调段落在 <i lang="en">read</i> 上，再移到 <i lang="en">book</i> 上。其余四句也试着读两遍。</p>']
    for (en,zh),first,second in zip(prompts,given.spans,whole.spans,strict=True):
        parts.append(f'<div class="contrast"><p><i lang="en">{escape(en)}</i><span>{escape(zh)}</span></p>'
                     f'<div><b>§13.16　两个调段</b>{typeset(first)}</div>'
                     f'<div><b>§13.17　一个调段</b>{typeset(second)}</div></div>')
    return ''.join(parts)+'</details>'


def voice_index(item,entries):
    """Names alongside the printed chart, with a link to each original symbol."""
    label=item.figure['图题']
    mark=item.images[0][0]
    blocks=[f'<details class="voicekey" open><summary>{label}　中文索引</summary>',
            '<p>选一个名字，在原图中查看位置。越往上，声区越高。越往右，共鸣越强。</p>',
            '<div class="voicelist">']
    for v in entries:
        num,en,cn,sign=(escape(v[field]) for field in ('编号','英文','中文','附标'))
        title=f'{label}　{num}　{cn}　{en}'+(f'　·　{sign}' if sign else '')
        blocks.append(f'<button type="button" title="{title}" aria-label="{title}" aria-haspopup="dialog" '
                      f'data-go="{mark}" data-number="{num}" data-box="{v["box"]}">'
                      f'<b>{num}</b><span>{cn}</span><span lang="en">{en}</span></button>')
    blocks.append('</div></details>')
    return ''.join(blocks)


def reader(edition=SAMPLE):
    items=build(edition)
    target=WORK/(edition.stem+'.html')
    pages={}
    nav=[]
    options=[]
    figures=[]
    notation_note=''
    output=[]
    terms=rows(TERMS)
    diagrams=ten.references(items,WORK,rows) if edition==TENTH else {}
    voices=fourteen.voice_boxes(items,WORK,rows) if edition==FOURTEENTH else {}
    topics=(twenty_two.TOPICS if edition==TWENTY_SECOND
            else fourteen.TOPICS if edition==FOURTEENTH else thirteen.TOPICS if edition==THIRTEENTH
            else twelve.TOPICS if edition==TWELFTH
            else eleven.TOPICS if edition==ELEVENTH
            else ten.TOPICS if edition==TENTH else TOPICS)
    evidence,dialog=form_view(items,edition) if edition in (*MAIN_EDITIONS,TWENTY_SECOND) else ({},'')
    page_label=(lambda p:438+p) if edition==TWENTY_SECOND else printed_page
    for x in items:
        if x.key in edition.groups:
            name,ss,where=edition.groups[x.key]
            nav.append(f'<a href="#{x.key}">{name}</a>')
            if output:
                output.append('</section>')
            output.append(f'<section id="{x.key}"><div class="range">{ss}　·　{where}</div>')
            if x.key=='D294':
                output.append(f'<h2>22　汉语的三个历史阶段（选段）</h2><p class="note">译注　{NOTE}</p>')
        links={}
        for r in x.src:
            mark=r['bookmark']
            if page_for(mark) not in links:
                links[page_for(mark)]=source(pages,mark,x.key[0])
        if x.key=='M2386':
            # The final flourish is the only object on the verso.
            mark=x.images[0][0]
            links[page_for(mark)]=source(pages,mark,x.key[0])
        forms=evidence.get(x.key,())
        icons=None
        if x.key in ('M777','M778'):
            icons={join(span):i for i,span in enumerate(x.spans[-9:],1)}
            assert len(icons)==9 and all(len(c)==1 for c in icons)
        content=typeset(x.zh,forms,icons,page_label)
        if x.figure:
            title=x.figure['图题']
            if x.role=='caption':
                short={'F369':'无沟与有沟狭音','F373':'颤音、轻击音和闪音',
                       'F376':'双侧与单侧边音','F385':'清辅音和浊辅音',
                       'F525':'发声类型与声门姿态','F554':'声襞、假声带与喉室',
                       'F593':'元音音素与近音的构音对比','F598':'静息时的构音器官','F602':'用手拢音',
                       'F619':'英国英语的四套元音图','F736':'用字母的高低表示语调',
                       'M739':'半软腭化元音音素的口腔剖面图和腭位图','M729':'边化元音音素',
                       'M789':'齿龈颤音、轻击音和闪音','M927':'软腭、腭穹隆与舌的分区'}
                description=short.get(x.key,join(x.zh).split('　',1)[1].split('（')[0])
                if edition==TENTH:
                    description={'M1680':'（双）边音','M1725':'（单侧）狭边音'}.get(
                        x.key,description.split('，')[0].rstrip('。'))
                    assert description
                title+='　'+description
            figures.append(f'<option value="{x.mark}">{escape(title)}</option>')
            note=f'<p class="reading"><b>译注</b>　{escape(x.figure["译注"])}</p>'
            if x.key in ('F416','M553','M2194'):
                notation_note=note
        if x.role=='section':
            label=join(x.zh).split()[0]
            options.append(f'<option value="{x.mark}">§{label}　{topics.get(x.key,topics.get(label,""))}</option>')
            content=re.sub(r'^([0-9.]+) ',r'<b class="number">\1</b> ',content)
        layout=''
        if x.key in diagrams:
            links['diagram']=diagram_button(diagrams[x.key])
            layout=' data-list="alternate"' if diagrams[x.key]['section']=='10.3.4' else ' data-list="1"'
        if edition==TWENTY_SECOND and x.role=='cell':
            cell,last=int(x.key[1:]),208
            if cell==89:
                figures.append('<option value="grid89">§22.34　希腊字母表</option>')
                output.append(f'<div class="gridlabel" id="grid89">古希腊语　字母、转写和读音 {"".join(links.values())}</div>'
                              '<div class="symbolgrid greek">')
            row,col=(int(x.src[0][k]) for k in ('table_row','table_column'))
            small=row+(20 if col>3 else 0)
            layout=(f' style="--r:{row};--c:{col};--rs:{small};--cs:{1+(col-1)%3}"'
                    f' data-line="{row%2}"')
            if join(x.en)!=join(x.zh):
                layout+=' data-gloss="1"'
            links.clear()
        elif edition==TWENTY_SECOND and x.role=='item':
            layout=' data-greek="1"'
        elif x.role=='cell':
            cell=int(x.key[1:])
            chapter=(twelve if edition==TWELFTH else eleven if edition==ELEVENTH
                     else eight if edition==EIGHTH else seven)
            if cell in chapter.GRIDS:
                h,w=chapter.GRIDS[cell]
                last=max(k for k in chapter.CELLS if cell<=k<cell+h*w)
                caption,guide=chapter.LABELS[cell].split('　　')
                kind={472:' examples',554:' metric',628:' equivalences'}.get(cell,'')
                if edition==ELEVENTH:
                    kind=' generic'
                if edition==TWELFTH:
                    kind=' syllables'
                else:
                    figures.append(f'<option value="grid{cell}">对照表　{guide if edition==ELEVENTH else caption}</option>')
                output.append(f'<div class="gridlabel" id="grid{cell}">{caption} {"".join(links.values())}'
                              f'<span class="gridguide">{guide}</span></div>'
                              f'<div class="symbolgrid{kind}">')
            row,col=(int(x.src[0][k]) for k in ('table_row','table_column'))
            layout=f' style="grid-area:{row}/{col};order:{100*col+row}"'
            if edition==TWELFTH:
                # Keep each phone series beside its label on a narrow screen too.
                if cell in twelve.HEADERS:
                    layout=f' data-scale="header" style="grid-area:{row}/1/{row+1}/3"'
                else:
                    layout+=f' data-scale="{"label" if col==1 else "example"}"'
            if edition==ELEVENTH and cell+2 in eleven.CONTINUATIONS:
                layout=f' style="grid-area:{row}/{col}/span 2;order:{100*col+row}"'
            if edition==SEVENTH and cell>=202 and not join(x.zh).startswith('['):
                layout+=' data-continued="1"'
            links.clear()
        output.append(f'<article class="{x.role}" id="{x.mark}"{layout}>'
                      f'<div class="pair"><div class="en" lang="en">{typeset(x.en,forms,icons,page_label)}</div>'
                      f'<div class="zh">{content}</div></div>'
                      f'<aside>{"".join(links.values())}</aside></article>')
        if x.role=='cell' and cell==last:
            output.append('</div>')
        for index,(mark,data,w,h) in enumerate(x.images):
            if mark in ORNAMENT_MARKS or (index and x.key in ('M720','M739')):
                output.append(f'<figure class="ornament" id="{mark}"><img loading="lazy" alt="页末花饰" '
                              f'width="{w*1.3:.0f}" src="data:image/png;base64,{B64(data)}"></figure>')
                continue
            ref=mark.removesuffix('_print')
            title=(x.figure['图题'] if x.figure else
                   '图 10.1　辅音音素表' if x.key=='M939' else join(x.zh).split(' ')[0]+'　音系图')
            if edition==TWENTY_SECOND:
                title=twenty_two.label(x.key)
                if len(x.images)>1:
                    title+=f'（{index+1}/{len(x.images)}）'
                if not index:
                    figures.append(f'<option value="{mark}">{twenty_two.label(x.key)}</option>')
            if x.key=='M1577':
                title='§10.6.5.2　中间发声的喉部图'
            if edition==TENTH and x.key=='M939':
                title+=f'　第 {index+1} 部分'
            output.append(f'<figure id="{mark}"><img loading="lazy" alt="{title}" style="width:{w*1.97:.0f}px" '
                          f'src="data:image/png;base64,{B64(data)}"><figcaption>{title}　'
                          f'{source(pages,ref,x.key[0])}{note if x.figure and not index else ""}</figcaption></figure>')
        if x.key in ('F430','M601','M2234'):
            output.append(notation_note)
        if x.note:
            output.append(f'<p class="reading"><b>译注</b>　{escape(x.note)}</p>')
        if x.key in voices:
            output.append(voice_index(x,voices[x.key]))
        if x.key=='M2487':
            output.append(question_pairs(next(item for item in items if item.key=='M2483'),x))
        if x.key=='M777':
            figures.append('<option value="key95">对照表　§9.5 位移图标（译注）</option>')
            output.append('<div class="iconkey" id="key95" role="group" aria-label="位移图标放大对照表">'
                          '<p>点选图标，标出上下两段中的同一符号。再点一次取消。</p>')
            for num,piece,label in nine.icon_key(x):
                output.append(f'<button type="button" data-pick="{num}" aria-pressed="false">'
                              f'<span class="npt" aria-hidden="true">{escape(piece.text)}</span>{label}</button>')
            output.append('</div>')
    output.append('</section>')
    if figures:
        options=['<optgroup label="小节">',*options,'</optgroup><optgroup label="图表">',*figures,'</optgroup>']
    tr=''.join('<tr>'+''.join('<td>'+escape(v)+'</td>' for v in t.values())+'</tr>' for t in terms)
    images=''.join(f'<img id="p{k}" alt="原书页面 {k}" loading="lazy" hidden '
                   f'src="data:image/png;base64,{v}">' for k,v in pages.items())
    intro=edition.intro
    if edition==THIRTEENTH:
        intro+=' 在中文版或对读版展开 §13.17 末尾的“逐句对照”，可以比较五个问句的两种读法。'
    if diagrams:
        intro+=' 点条目旁的“图中”按钮，查看配图和框出的音标。'
    if voices:
        intro+=' 在中文版或对读版点选图下的译名，可以在图中找出这 65 个例子的位置。'
    if diagrams or voices:
        dialog+=('<dialog id="diagram" aria-labelledby="diagramTitle"><div class="dialogbar">'
                 '<span id="diagramTitle"></span><button id="scaleDiagram">放大</button>'
                 '<button id="closeDiagram" autofocus>关闭</button></div>'
                 '<div id="pan"><div id="drawing"><span id="spot" hidden></span></div></div></dialog>')
    data={'font':B64(WPS_FONT.read_bytes()),'chill':webfont(),'nav':''.join(nav),'intro':intro+(' 点带下划虚线的音标，可以对照同一字符的两种原印字形。' if evidence else ''),
          'variants':dialog,'body':'\n'.join(output),
          'edition':edition.name,'options':''.join(options),
          'terms':tr,'images':images,'count':str(len(terms)),'pairs':str(len(items))}
    page=re.sub(r'{{([a-z]+)}}',lambda m:data[m[1]],TEMPLATE.read_text(encoding='utf8'))
    root=html.fromstring(page)
    assert len(root.xpath('//article'))==len(items)
    reverse=unalias()
    for x,a in zip(items,root.xpath('//article')):
        for lang in ('zh','en'):
            block,=a.xpath('.//div[@class=$name]',name=lang)
            assert block.text_content()==join(getattr(x,lang)),x.key
        assert [n.text_content().translate(reverse) for n in a.xpath('.//span[@class="phon"]')]==[
            join(g).translate(reverse) for g in x.spans]
    assert set(root.xpath('//@data-page'))==set(pages)
    assert len(root.xpath('//figure'))==sum(len(x.images) for x in items)
    assert [n.text_content() for n in root.xpath('//p[@class="reading"]')]==[
        '译注　'+(x.note or x.figure['译注']) for x in items if x.figure or x.note]
    assert len(set(root.xpath('//@id')))==len(root.xpath('//@id'))
    assert set(root.xpath('//option[@value!=""]/@value'))<=set(root.xpath('//article/@id|//div[@class="gridlabel" or @class="iconkey"]/@id|//figure/@id'))
    if dialog:
        links=root.xpath('//@data-sid')
        assert len(links)==2*sum(map(len,evidence.values()))
        assert set(links)<=set(root.xpath('//@data-design'))
        if edition not in (NINTH,TENTH,ELEVENTH,TWELFTH,TWENTY_SECOND):
            assert set(links)==set(root.xpath('//@data-design'))
    if diagrams or voices:
        assert len(root.xpath('//@data-go'))==(651 if diagrams else 65)
        assert set(root.xpath('//@data-go'))<=set(root.xpath('//figure/@id'))
    coverage(root.find('body').text_content())
    target.write_text(page,encoding='utf8')
    print(target.name,len(pages),'source pages, verified all parallel paragraphs and example groups')


if __name__=='__main__':
    reader(select_edition())

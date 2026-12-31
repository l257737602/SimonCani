"""Locate chapter 2 examples by source position and verify the WPS proof glyphs."""
from bisect import bisect_right
from itertools import accumulate, groupby
from struct import iter_unpack

from docx import Document
from fontTools.pens.recordingPen import RecordingPen
from fontTools.ttLib import TTFont
from pypdf import PdfReader

from wps_proof import QA, WORK, WPS_FONT, WPS_NAME, audit_pdf, inspect_font
from zh_book import body_paragraphs, SECOND, build, example_ranges, join, save_table, unalias


def compact(text):
    return ''.join(text.split())


def audit_glyphs(doc,path,font):
    """Check actual Identity-H glyph numbers and CFF paths independently of ToUnicode."""
    pdf=PdfReader(path)
    subsets={}
    painted=[]
    for page in pdf.pages:
        fonts=page['/Resources']['/Font']
        for ref in fonts.values():
            if ref.idnum not in subsets:
                subsets[ref.idnum]=inspect_font(ref)
        active=None
        for args,op in page.get_contents().operations:
            if op==b'BT':
                active=None
            elif op==b'Tf':
                active=fonts.raw_get(args[0]).idnum
            elif op in (b'Tj', b'TJ'):
                assert active is not None
                if subsets[active]:
                    # The terminology pass split some original WPS text runs
                    # into TJ arrays. Numbers position the next string and
                    # every string still carries big-endian Identity-H GIDs.
                    for value in (args[0] if op==b'TJ' else args):
                        if isinstance(value,(int,float)):
                            continue
                        painted.extend(g for g, in iter_unpack('>H',value.original_bytes))
            elif op in (b"'",b'"'):
                raise ValueError('New WPS text operator, review the drawing stream')
    # This WPS export uses a single NPT subset and sets Tf inside every BT.
    subset,=[s for s in subsets.values() if s]
    _,indices,top,aliases,cmap=subset
    assert aliases and cmap==font.getBestCmap()
    wanted=[font.getGlyphID(cmap[ord(c)]) for p in body_paragraphs(doc) for run in p.runs
            if run.font.name==WPS_NAME for c in compact(run.text)]
    drawn=[gid for gid in painted if not chr(indices[gid]).isspace()]
    assert drawn==wanted,(path,len(drawn),len(wanted))
    original=font['CFF '].cff[0].CharStrings
    for gid in set(drawn):
        name=top.charset[gid]
        a,b=RecordingPen(),RecordingPen()
        original[name].draw(a)
        top.CharStrings[name].draw(b)
        assert a.value and a.value==b.value,(path,gid,name)
    print(path.name,len(drawn),'non-space SimonCani glyphs,',len(set(drawn)),'outlines verified')


def proof_index(stem,reverse,font):
    master=WORK/(stem+'.docx')
    proof=WORK/(stem+'-proof.pdf')
    pages=audit_pdf(master,proof)
    doc=Document(master)
    audit_glyphs(doc,proof,font)
    return index_pages(doc,pages,reverse)


def index_pages(doc,pages,reverse):
    """Map non-space text offsets in the proof to the DOCX bookmarks."""
    body=''.join(pages)
    ends=list(accumulate(map(len,pages)))
    offsets={}
    pos=0
    for p in body_paragraphs(doc):
        text=compact(p.text.translate(reverse))
        assert body[pos:pos+len(text)]==text
        for name in p._p.xpath('.//w:bookmarkStart/@w:name'):
            assert name not in offsets
            offsets[name]=(pos,text)
        pos+=len(text)
    assert pos==len(body)

    def locate(mark,before='',example=None):
        base,para=offsets[mark]
        left=len(compact(before))
        matched=para if example is None else compact(example)
        assert para[:left]==compact(before) and matched and para[left:left+len(matched)]==matched
        start=bisect_right(ends,base+left)+1
        end=bisect_right(ends,base+left+len(matched)-1)+1
        return str(start) if start==end else f'{start}–{end}'
    return locate


def example_table(items,single,dual,reverse):
    """Find the original line for each example and both translated page locations."""
    source={'F':'FIRST','M':'MAIN','D':'第 22 章合卷'}[items[0].key[0]]
    table=[['小节','段落','段内组号',source+' 文件页','原文首书签','原文末书签','首行起始字符（从 1 起）',
            '中文校样页','对读中文页','对读英文页','英文母稿码位（含空格）']]
    picked={}
    section=''
    for x in items:
        if x.role=='section':
            section=join(x.zh).split()[0]
        line_ends=list(accumulate(len(r['text']) for r in x.src))
        raw=join(x.en)
        zh=''
        slots={}
        for n,pieces in groupby(x.zh,key=lambda p:p.token):
            group=join(pieces).translate(reverse)
            if n:
                slots[n]=(zh,group)
            zh+=group
        ranges=list(example_ranges(x.key,raw,reverse))
        assert len(ranges)==len(x.spans)==len(slots)
        for n,(a,b) in enumerate(ranges,1):
            before=raw[:a].translate(reverse)
            text=raw[a:b].translate(reverse)
            lead,translated=slots[n]
            assert text==translated==join(x.spans[n-1]).translate(reverse)
            row=bisect_right(line_ends,len(before))
            tail=bisect_right(line_ends,len(before)+len(text)-1)
            start=len(before)-(line_ends[row-1] if row else 0)
            lines=x.src[row:tail+1]
            assert ''.join(r['text'] for r in lines)[start:start+len(text)]==text
            mark='ZH_'+x.mark
            table.append([section,x.key,n,'–'.join(dict.fromkeys(r['pdf_page'] for r in lines)),
                          lines[0]['bookmark'],lines[-1]['bookmark'],start+1,
                          single(mark,lead,text),dual(mark,lead,text),dual(mark if x.role=='cell' and join(x.en)==join(x.zh) else 'EN_'+x.mark,before,text),
                          ' '.join(f'U+{ord(c):04X}' for c in text)])
            picked[x.key,n]=text
    return table,picked


def check():
    items=build(SECOND)
    reverse=unalias()
    font=TTFont(WPS_FONT)
    single=proof_index(SECOND.stem,reverse,font)
    dual=proof_index(SECOND.stem+'-EN',reverse,font)
    table,picked=example_table(items,single,dual,reverse)
    assert [r[4] for r in table if r[1:3]==['F415',7]]==['FIRST_43_1699']
    assert len(picked)==len(table)-1==227
    assert sum(r[0]=='2.20' for r in table)==43
    assert len({picked['F313',n] for n in range(1,7)})==6
    assert picked['F362',7].count('-')==24
    assert [picked['F392',n] for n in (1,2,3)]==['°','⁕','‹&›']
    assert picked['F403',1]=='// //' and picked['F404',1]=='[[ ]]'
    assert picked['F415',7].endswith('\U000f0271]')
    assert all('\U000f0271' in picked[k,1] for k in ('F420','F422','F426'))
    assert picked['F433',12]!=picked['F433',13]=='/fəˈnɛtɪks/'
    # Keep the caption and the 14 editable rows together in both proofs.
    fig=[x.mark for x in items if 416<=int(x.key[1:])<=430]
    assert len(fig)==15
    for locate,langs in [(single,['ZH_']),(dual,['EN_','ZH_'])]:
        page,={locate(lang+mark) for mark in fig for lang in langs}
        assert page.isdecimal()
        print('Fig. 2.11, 14 editable lines on page',page)
    QA.mkdir(exist_ok=True)
    dest=QA/(SECOND.stem+'-check.tsv')
    save_table(dest,table)
    print(dest.name,len(picked),'examples located in both proofs')


if __name__=='__main__':
    check()

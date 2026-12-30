"""Verify the Natural Tonetics title page, chapter 12 figures and examples."""
import argparse
import re
from pathlib import Path

import pypdfium2 as pf
import pypdfium2.raw as raw

from check_second_proof import example_table, compact
from check_seventh_proof import prepare
from lo_proof import proof
from wps_proof import WORK, QA, proof_pages
from zh_book import build, TWELFTH, join, rows, save_table, unalias
from zh_pdf_font import check_pdf


def check_layout(stem,items,locate):
    dual=stem.endswith('-EN')
    dest=WORK/(stem+'-proof.pdf')
    pages=proof_pages(WORK/(stem+'.docx'),dest)
    count,chinese=check_pdf(dest)
    assert count==len(pages) and chinese>0
    figures=[]
    with pf.PdfDocument(dest) as pdf:
        for num,page in enumerate(pdf,1):
            figures.extend(num for _ in page.get_objects(filter=[raw.FPDF_PAGEOBJ_IMAGE]))
            page.close()
    marks=[m for x in items for m,*_ in x.images]
    images=dict(zip(marks,figures,strict=True))
    assert len(images)==9
    table_page=None
    for x in items:
        idx=int(x.key[1:])
        if not (x.images or x.figure or x.role=='cell' or idx<=2171):
            continue
        number=locate('ZH_'+x.mark)
        assert number.isdecimal(),(x.key,number)
        if dual and join(x.en)!=join(x.zh):
            assert locate('EN_'+x.mark)==number,x.key
        num=int(number)
        if idx<=2171:
            assert num==1,x.key
        if idx==2194:
            table_page=num
        if x.role=='cell':
            assert table_page==num,(x.key,table_page,num)
        for mark,*_ in x.images:
            assert images[mark]==num,(x.key,mark,images[mark],num)
        if x.figure:
            assert compact(x.figure['译注']) in pages[num-1],x.key
    print(stem,count,'pages,',chinese,'Chinese characters, 9 images, fig 12.1 on',table_page)


def check_tones(picked):
    """Match the 33 symbols by position, including the printed exceptions."""
    tones=[chr(int(r['display_code'][2:],16)) for r in rows(Path(__file__).with_name('tones.tsv'))
           if r['figure']=='12.3']
    assert len(tones)==len(set(tones))==33
    groups=[picked['M2293',n][1:-1].split() for n in range(1,6)]
    assert groups[0]==tones[:5] and groups[2]==tones[9:13]
    assert [i for i,(a,b) in enumerate(zip(groups[1],tones[5:9],strict=True)) if a!=b]==[0,3]
    assert len(groups[4])==4 and groups[4][-2]==groups[4][-1]
    old,single,compound=[re.findall(r'([^,; \[\]]+?)\ue8bf',picked['M2286',n]) for n in (1,2,3)]
    assert len(old)==len(single)==8 and all(len(t)>1 for t in old)
    assert len(compound)==20 and set(compound)==set(tones[13:])
    assert set(single)<set(compound)
    examples=[picked['M2317',i][1:-1] for i in range(7,21)]
    assert set(examples[:7])<set(compound) and all(len(t)>1 for t in examples[7:])
    pairs=dict(zip(old,single))
    assert all(pairs.get(a,b)==b for a,b in zip(examples[7:],examples[:7]))


def verify(folder):
    items=build(TWELFTH)
    stem=TWELFTH.stem
    locations=[]
    for suffix in ('','-EN'):
        locate=proof(folder,stem+suffix)
        check_layout(stem+suffix,items,locate)
        locations.append(locate)
    table,picked=example_table(items,*locations,unalias())
    assert len(picked)==len(table)-1==594
    assert [k for k,t in picked.items() if t.count('[')!=t.count(']')]==[('M2322',3),('M2371',5)]
    check_tones(picked)
    save_table(QA/(stem+'-check.tsv'),table)
    print(stem,len(picked),'groups matched to original and parallel pages')


if __name__=='__main__':
    cli=argparse.ArgumentParser(description=__doc__)
    cli.add_argument('folder',type=Path)
    cli.add_argument('--prepare',action='store_true')
    args=cli.parse_args()
    if args.prepare:
        prepare(args.folder,TWELFTH)
    else:
        verify(args.folder)

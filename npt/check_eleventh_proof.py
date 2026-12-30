"""Verify chapter 11 captions, examples and the two-column symbol key."""
import argparse
from pathlib import Path

import pypdfium2 as pf
import pypdfium2.raw as raw

from check_second_proof import example_table, compact
from check_seventh_proof import prepare
from lo_proof import proof
from wps_proof import WORK, QA, proof_pages
from zh_book import build, eleven, ELEVENTH, join, save_table, unalias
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
    assert len(images)==14
    panels={}
    for x in items:
        if not x.images and x.role!='cell':
            continue
        idx=int(x.key[1:])
        number=locate('ZH_'+x.mark)
        assert number.isdecimal(),(x.key,number)
        if dual and join(x.en)!=join(x.zh):
            assert locate('EN_'+x.mark)==number,x.key
        num=int(number)
        if x.role=='cell':
            start=max(k for k in eleven.PANELS if k<=idx)
            assert panels.setdefault(start,num)==num,(x.key,panels,num)
        for mark,*_ in x.images:
            assert images[mark]==num,(x.key,mark,images[mark],num)
        if x.figure:
            assert compact(x.figure['译注']) in pages[num-1],x.key
    assert len(set(panels.values()))==4
    assert panels[2001]==images[items[eleven.ORDER.index(1999)].images[0][0]]
    print(stem,count,'pages,',chinese,'Chinese characters, 14 images, symbol tables',panels)


def verify(folder):
    items=build(ELEVENTH)
    stem=ELEVENTH.stem
    locations=[]
    for suffix in ('','-EN'):
        locate=proof(folder,stem+suffix)
        check_layout(stem+suffix,items,locate)
        locations.append(locate)
    table,picked=example_table(items,*locations,unalias())
    assert len(picked)==len(table)-1==615
    assert [k for k,t in picked.items() if t.count('[')!=t.count(']')]==[('M1881',4),('M1888',1)]
    save_table(QA/(stem+'-check.tsv'),table)
    print(stem,len(picked),'groups matched to original and parallel pages')


if __name__=='__main__':
    cli=argparse.ArgumentParser(description=__doc__)
    cli.add_argument('folder',type=Path)
    cli.add_argument('--prepare',action='store_true')
    args=cli.parse_args()
    if args.prepare:
        prepare(args.folder,ELEVENTH)
    else:
        verify(args.folder)

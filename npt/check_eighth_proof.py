"""Verify both chapter 8 proofs, including the editable table in figure 8.11."""
from pathlib import Path
import argparse

from docx import Document
from check_second_proof import example_table
from check_seventh_proof import prepare
from lo_proof import check_figures, proof
from wps_proof import QA, WORK
from zh_book import EIGHTH, build, save_table, eight, unalias, join


def check(folder):
    items=build(EIGHTH)
    stem=EIGHTH.stem
    single=proof(folder,stem)
    dual=proof(folder,stem+'-EN')
    for name,locate in [(stem,single),(stem+'-EN',dual)]:
        check_figures(items,name,locate)
        doc=Document(WORK/(name+'.docx'))
        for grid,(start,(h,w)) in zip(doc.tables,eight.GRIDS.items(),strict=True):
            assert (len(grid.rows),len(grid.columns))==(h,w)
            slots={start+i:c.text for i,c in enumerate(grid._cells)}
            assert {i for i,t in slots.items() if not t}==set(slots)&eight.BLANK
            pages=set()
            for x in items:
                pos=int(x.key[1:])
                if pos in slots or (start==554 and pos==553):
                    pages.add(locate('ZH_'+x.mark))
                    if locate is dual and join(x.en)!=join(x.zh):
                        pages.add(locate('EN_'+x.mark))
            assert len(pages)==1,(start,pages)
            page,=pages
            assert page.isdecimal()
            print(name,h,'x',w,'editable table on page',page)
    table,picked=example_table(items,single,dual,unalias())
    assert len(picked)==len(table)-1==773

    def group(i):
        return [v for (key,n),v in picked.items() if key==f'M{i}']

    assert group(388)[1::2]==['2F','0A','9A','6C','2C']
    assert group(389)[:5]==['0','o','O','o','1'] and group(389)[6]=='I'
    assert group(390)[0].split()==list('0123456789') and len(group(390)[1].split())==10
    assert len(set(group(436)))==9
    assert [len(group(i)) for i in (544,550,622)]==[35,28,39]
    assert group(474)==['[i] vivir'] and group(525)==['[ɒ] hot']
    assert 'ɤ̞' in group(629)[0] and 'ʌ̝' in group(629)[0]
    assert 'ɒ̈' in group(707)[0] and 'ɒ̟' in group(707)[0]
    for lo,hi,count in [(474,525,52),(566,601,30),(628,707,78)]:
        assert sum(len(group(i)) for i in range(lo,hi+1))==count
    dest=QA/(stem+'-check.tsv')
    save_table(dest,table)
    print(dest.name,len(picked),'groups located in both proofs')


if __name__=='__main__':
    cli=argparse.ArgumentParser(description=__doc__)
    cli.add_argument('folder',type=Path)
    cli.add_argument('--prepare',action='store_true')
    args=cli.parse_args()
    if args.prepare:
        prepare(args.folder,EIGHTH)
    else:
        check(args.folder)

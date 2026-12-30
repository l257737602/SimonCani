"""Audit chapter 13, including the paired diagrams and three-way readings."""
import argparse
from pathlib import Path

from check_second_proof import example_table
from check_seventh_proof import prepare
from lo_proof import check_figures, proof
from wps_proof import WORK, QA
from zh_book import build, THIRTEENTH, thirteen, save_table, unalias
from zh_pdf_font import check_pdf


def check_layout(stem,items,locate):
    check_figures(items,stem,locate)
    count,chinese=check_pdf(WORK/(stem+'-proof.pdf'))
    assert count>0 and chinese>0
    index={int(x.key[1:]):x.mark for x in items}
    langs=('EN_','ZH_') if stem.endswith('-EN') else ('ZH_',)
    readings=[]
    for group in thirteen.READINGS:
        pages={locate(lang+index[i]) for i in group for lang in langs}
        assert len(pages)==1 and next(iter(pages)).isdecimal(),(stem,group,pages)
        readings.append(pages.pop())
    last={locate(lang+index[i]) for i in (2594,2599) for lang in langs}
    assert last=={str(count)},(stem,last,count)
    print(stem,count,'pages,',chinese,'Chinese characters, readings on',readings)


def verify(folder):
    items=build(THIRTEENTH)
    stem=THIRTEENTH.stem
    locations=[]
    for suffix in ('','-EN'):
        locate=proof(folder,stem+suffix)
        check_layout(stem+suffix,items,locate)
        locations.append(locate)
    table,picked=example_table(items,*locations,unalias())
    assert len(picked)==len(table)-1==275
    assert all(t.count('[')==t.count(']') for t in picked.values())
    assert picked['M2404',1]=='[\U000f0be7]'
    assert picked['M2435',1]=='/ /'
    assert [picked['M2460',i] for i in (1,3,5,7)]==['/./','/?/','/;/','/,/']
    assert picked['M2512',5]==picked['M2512',7] and picked['M2512',6]!=picked['M2512',8]
    assert all(picked['M2563',n].startswith('\U000f018d\U000f0b85[') and
               picked['M2563',n].endswith(']\U000f0191') for n in range(1,7))
    assert [picked['M2597',n] for n in range(1,13,2)]==['/?/']*2+['/;/']*4
    assert picked['M2597',2]==picked['M2597',12] and picked['M2597',4]==picked['M2597',8]
    save_table(QA/(stem+'-check.tsv'),table)
    print(stem,len(picked),'groups matched to original and parallel pages')


if __name__=='__main__':
    cli=argparse.ArgumentParser(description=__doc__)
    cli.add_argument('folder',type=Path)
    cli.add_argument('--prepare',action='store_true')
    args=cli.parse_args()
    if args.prepare:
        prepare(args.folder,THIRTEENTH)
    else:
        verify(args.folder)

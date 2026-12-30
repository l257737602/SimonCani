"""Verify both chapter 9 editions, including symbols that differ by one stroke."""
from pathlib import Path
import argparse

from check_second_proof import example_table
from check_seventh_proof import prepare
from lo_proof import check_figures, proof
from wps_proof import QA
from zh_book import NINTH, build, nine, save_table, unalias


def check(folder):
    items=build(NINTH)
    stem=NINTH.stem
    single=proof(folder,stem)
    dual=proof(folder,stem+'-EN')
    for name,locate in [(stem,single),(stem+'-EN',dual)]:
        check_figures(items,name,locate)
        icons={locate('NOTE9_'+str(num)) for num,_ in nine.ICONS}
        assert len(icons)==1 and next(iter(icons)).isdecimal()
        last=next(x for x in items if x.key=='M926')
        pages={locate('ZH_'+last.mark)}
        if locate is dual:
            pages.add(locate('EN_'+last.mark))
        assert len(pages)==1 and next(iter(pages)).isdecimal(),pages
        print(name,'displacement key on page',icons.pop(),'l/r examples on page',pages.pop())
    table,picked=example_table(items,single,dual,unalias())
    assert len(picked)==len(table)-1==812

    def group(i):
        return [v for (key,n),v in picked.items() if key==f'M{i}']

    assert group(777)[4:]==group(778)==[chr(c) for c in range(0xf05c9,0xf05d2)]
    assert group(788)==group(789)==['[r]','[\U000f0255]','[\ue59d]']
    assert group(802)[1]==group(803)[2]
    assert group(833)[5]=='[[ ]]' and group(868)[:2]==['[ ]','[[∅]]']
    assert group(846)[1:3]==['[t\U000f0662, dʤ]','[tʃ, d\U000f02f7]']
    assert group(846)[-1]=='/ˈfa\U000f0662\U000f0662e, ˈrɛʤʤe/'
    assert group(861)[:2]==['≡ ¹∕₃','≡ ²∕₃']
    assert group(897)[6:8]==['[g]','[ɡ]']
    assert group(901)[1:4:2]==['shū','rén'] and group(901)[4]!=group(901)[5]
    assert group(908)[14:16]==['[\U000f0255rː]','[rː\U000f0255]']
    assert group(921)[0]==group(923)[1]=='//r//'
    assert len(group(926))==36 and group(926)[-2]=='/perparˈ\U000f011fare/'
    dest=QA/(stem+'-check.tsv')
    save_table(dest,table)
    print(dest.name,len(picked),'groups located in both proofs')


if __name__=='__main__':
    cli=argparse.ArgumentParser(description=__doc__)
    cli.add_argument('folder',type=Path)
    cli.add_argument('--prepare',action='store_true')
    args=cli.parse_args()
    if args.prepare:
        prepare(args.folder,NINTH)
    else:
        check(args.folder)

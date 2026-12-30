"""Check both chapter 5 proofs from a directory of original LibreOffice exports."""
from pathlib import Path
import argparse

from check_second_proof import example_table
from lo_proof import check_figures, proof
from wps_proof import QA
from zh_book import FIFTH, build, save_table, unalias


def check(folder):
    items=build(FIFTH)
    single=proof(folder,FIFTH.stem)
    dual=proof(folder,FIFTH.stem+'-EN')
    check_figures(items,FIFTH.stem,single)
    check_figures(items,FIFTH.stem+'-EN',dual)
    table,picked=example_table(items,single,dual,unalias())
    assert len(picked)==len(table)-1==72

    def group(i):
        return [s for (key,n),s in picked.items() if key==f'F{i}']

    assert group(582)==['/au/','/ja/']
    assert picked['F583',4]=='[ka, sa, \U000f011fa, ma]'
    assert picked['F584',5]==picked['F584',12]!=picked['F584',13]
    assert picked['F584',14]=='/ˈdia, ˈbwei/'
    assert group(585)[:2]==group(585)[2:4] and picked['F585',5]=='mi-a, mi-o, mi-e'
    # An internal slash separates alternatives. It does not close the brackets.
    assert group(586)[7:11:2]==['[jV]','[wV]']
    assert group(586)[-2:]==['/ʊu/','[ʊu/μu]']
    assert picked['F588',1]=='lill'
    assert '\U000f0312' in picked['F590',3] and '\U000f0312' in picked['F590',4]
    assert picked['F591',4]=='[ɪi, ʊu/μu]'
    assert group(592)[:2]==group(592)[-2:][::-1]
    assert group(593)==['[i, u]','[j, w]','[\ue531, \ue53b]']
    assert group(595)==group(593)[:2]
    assert group(596)[-3:]==['/j, w/','[\ue531]','[\ue53b]']
    assert [im[0] for item in items for im in item.images]==[
        'FIRST_71_2943','FIRST_72_fig5_2','FIRST_72_fig5_3']
    dest=QA/(FIFTH.stem+'-check.tsv')
    save_table(dest,table)
    print(dest.name,len(picked),'examples located in both proofs')


if __name__=='__main__':
    cli=argparse.ArgumentParser(description=__doc__)
    cli.add_argument('folder',type=Path)
    check(cli.parse_args().folder)

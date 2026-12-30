"""Check both chapter 4 proofs from a directory of original LibreOffice exports."""
from pathlib import Path
import argparse

from check_second_proof import example_table
from lo_proof import check_figures, proof
from wps_proof import QA
from zh_book import FOURTH, build, save_table, unalias


def check(folder):
    items=build(FOURTH)
    single=proof(folder,FOURTH.stem)
    dual=proof(folder,FOURTH.stem+'-EN')
    check_figures(items,FOURTH.stem,single)
    check_figures(items,FOURTH.stem+'-EN',dual)
    table,picked=example_table(items,single,dual,unalias())
    assert len(picked)==len(table)-1==127

    def group(i):
        return [s for (key,n),s in picked.items() if key==f'F{i}']

    assert group(516)==['[t, \U000f0159, ʈ, \ue2aa]']
    assert group(518)[3:5]==['kēkídi','κηκίδι']
    assert group(522)==['²∕₃','¹∕₃']
    assert group(523)==[f'{n}00 c/s' for n in range(1,5)]
    # Distinguish the three small laryngoids next to the word examples.
    assert group(528)[4::5]==['\U000f02e7','\U000f02e5']
    assert picked['F529',3]=='\U000f02e6'
    assert group(530)[2::3]==['bàba','bàgōng','\U000f02e5']
    assert len(set(group(533)[:4]))==4
    assert group(533)[4:]==['/ˈmʊʊʌ/','[ˈmʊʊ\ue018]','/ˈmʊʊ\U000f02efʌ/','[ˈmʊ\U000f02f0\ue018]']
    assert '\U000f0271' in picked['F535',2]
    assert group(538)==['\U000f018d'+x+'\U000f0191' for x in
                        ['\U000f02f3','\U000f02f4','\U000f02f5\U000f02f5']]
    assert group(567)[3]==picked['F570',1] and len(set(group(567)[:3]))==3
    assert picked['F574',1]=='[\u04af]'
    assert picked['F574',5].startswith('[[') and picked['F574',5].endswith(']]')
    assert len(set(group(576)))==8 and picked['F576',8]=='[m; p, b]'
    dest=QA/(FOURTH.stem+'-check.tsv')
    save_table(dest,table)
    print(dest.name,len(picked),'examples located in both proofs')


if __name__=='__main__':
    cli=argparse.ArgumentParser(description=__doc__)
    cli.add_argument('folder',type=Path)
    check(cli.parse_args().folder)

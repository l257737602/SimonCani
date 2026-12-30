"""Check both chapter 3 proofs from a directory of original LibreOffice exports."""
from pathlib import Path
import argparse

from check_second_proof import example_table
from lo_proof import proof
from wps_proof import QA
from zh_book import THIRD, build, save_table, unalias


def check(folder):
    items=build(THIRD)
    single=proof(folder,THIRD.stem)
    dual=proof(folder,THIRD.stem+'-EN')
    table,picked=example_table(items,single,dual,unalias())
    assert len(picked)==len(table)-1==35
    def group(i):
        return [s for (key,n),s in picked.items() if key==f'F{i}']
    first,second=group(438)
    assert first.count('-')==2 and second.count('-')==6
    assert first.replace('-','')==second.replace('-','')
    assert group(453)==['ōs, ōris','ὀρός','orós']
    assert group(464)==['[μ]','[ʉ]','[u]']
    assert len(set(group(466)))==9 and sum(s.startswith('[ˈw') for s in group(466))==6
    assert group(472)==['/təˈdɛɪ./','/¿təˈdɛɪ?/']
    assert group(479)==[':-)',';-)',':\xa0)',':o)',':-(',':o(','‹:-(','›:-(']
    assert group(487)[2]=='[σˑɷ, ɜˑɷ] → /ɔʊ/ → ⟨o⟩'
    assert group(488)==group(487)[:2][::-1]
    assert group(489)==['fines and phones','tines and tones','p’s and q’s']
    assert [row[4:6] for row in table if row[1:3]==['F487',3]]==[
        ['FIRST_54_2618','FIRST_54_2697']]
    dest=QA/(THIRD.stem+'-check.tsv')
    save_table(dest,table)
    print(dest.name,len(picked),'examples located in both proofs')


if __name__=='__main__':
    cli=argparse.ArgumentParser(description=__doc__)
    cli.add_argument('folder',type=Path)
    check(cli.parse_args().folder)

"""Check the chapter 6 proofs and the tone and stress examples in both editions."""
import argparse
from pathlib import Path

from check_second_proof import example_table
from lo_proof import check_figures, proof
from wps_proof import QA
from zh_book import SIXTH, build, save_table, unalias


def verify_sixth(picked):
    def group(i):
        return [s for (key,n),s in picked.items() if key==f'F{i}']

    assert sum(604<=int(k[1:])<=741 for k,n in picked)==301
    assert group(611)[-3:]==['⟨e, o⟩','/e, ɛ/','/o, ɔ/']
    assert group(616)[0:6]==['/ˈ/','/ː/','/ˈʃtat/','/ˈʃtaːt/','[ ]','/ /']
    assert picked['F624',1]=='leasure' and picked['F626',1]=='/ˈkade, kadde/'
    assert group(679)[:2]==['/ʧ ʤ/','/tʃ, d\U000f02f7/']
    assert [s[:3] for s in group(702)]==['/ˈ/','/ˈf','/fˈ','/fá','/ˌ/','/ˈd','/dˈ','/dá']
    assert picked['F704',2]=='terminó'
    assert [s for s in group(705) if not s.startswith('/')]==[
        'termino','principi','princípi','término','termino','príncipi','príncipi']
    assert [s.count(',') for s in group(712)]==[0,1,2,2,3]*2
    assert group(716)==['ró, ro, rò','/\U000f018bro, ˈro, \U000f019dro/']
    assert group(717)==['mā, má, mǎ, mà','/\U000f018bma, \U000f0198ma, \U000f019ama, \U000f0199ma/']
    assert group(725)[:2]==['/. ? ;/','/ /']
    assert group(727)[2:4]==group(735)==['\U000f0335','\U000f0336']
    assert group(734)[-3:]==['D\U000f028b','D\U000f0337','[ʤ]']
    assert group(739)[::4]==['/./','/?/','/;/']
    assert group(739)[1:6:4]==group(727)[:2]
    assert picked['F739',6].endswith('\U000f0271]')


def check(folder):
    items=build(SIXTH)
    single=proof(folder,SIXTH.stem)
    dual=proof(folder,SIXTH.stem+'-EN')
    check_figures(items,SIXTH.stem,single)
    check_figures(items,SIXTH.stem+'-EN',dual)
    table,picked=example_table(items,single,dual,unalias())
    assert len(picked)==len(table)-1==301
    verify_sixth(picked)
    dest=QA/(SIXTH.stem+'-check.tsv')
    save_table(dest,table)
    print(dest.name,len(picked),'examples located in both proofs')


if __name__=='__main__':
    cli=argparse.ArgumentParser(description=__doc__)
    cli.add_argument('folder',type=Path)
    check(cli.parse_args().folder)

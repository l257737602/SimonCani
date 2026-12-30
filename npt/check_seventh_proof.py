"""Stage and verify chapter 7, including shared cells and the printed variants."""
from pathlib import Path
import argparse

from docx import Document
from check_second_proof import example_table
from lo_proof import check_figures, proof
from wps_proof import QA, WORK, WPS_NAME, contents, qn
from zh_book import SEVENTH, build, save_table, seven, unalias


def prepare(folder,edition=SEVENTH):
    """Disable automatic ligatures in LibreOffice's export copies, including cells."""
    staging=folder/'input'
    staging.mkdir(exist_ok=True,parents=True)
    for suffix in ('','-EN'):
        src=WORK/(edition.stem+suffix+'.docx')
        dest=staging/src.name
        assert src.resolve()!=dest.resolve()
        doc=Document(src)
        count=0
        for face in doc.element.body.xpath('.//w:rFonts'):
            for kind in ('ascii','hAnsi','eastAsia','cs'):
                k=qn('w:'+kind)
                if face.get(k)==WPS_NAME:
                    face.set(k,WPS_NAME+':liga=0')
                    count+=1
        assert count
        doc.save(dest)
        assert contents(src)==contents(dest)
        print(dest,'text, bookmarks and embedded font unchanged')


def check(folder):
    items=build(SEVENTH)
    stem=SEVENTH.stem
    single=proof(folder,stem)
    dual=proof(folder,stem+'-EN')
    for name,locate in [(stem,single),(stem+'-EN',dual)]:
        check_figures(items,name,locate)
        doc=Document(WORK/(name+'.docx'))
        for grid,(start,(h,w)) in zip(doc.tables,seven.GRIDS.items(),strict=True):
            assert (len(grid.rows),len(grid.columns))==(h,w)
            slots={start+i:c.text for i,c in enumerate(grid._cells)}
            assert {i for i,t in slots.items() if not t}==set(slots)&seven.BLANK
            page,={locate('ZH_'+x.mark) for x in items if int(x.key[1:]) in slots}
            assert page.isdecimal()
            print(name,h,'x',w,'editable table on page',page)
    table,picked=example_table(items,single,dual,unalias())
    assert len(picked)==len(table)-1==913
    assert {int(k[1:]) for k,n in picked if 119<=int(k[1:])<=198 or 202<=int(k[1:])<=321}==seven.CELLS
    def group(i):
        return [v for (key,n),v in picked.items() if key==f'M{i}']
    assert group(11)[10]=='[k͡p, ɡ͡b]' and group(98)[12]=='[d̚]'
    assert group(37)[-5:]==['[ɤ]']*3+['[ɣ]']*2
    assert group(113)[24:26]==group(113)[:2]
    assert group(116)[2].startswith('*/ˈH')
    assert group(320)[0].startswith('[ʤ]') and '[' not in group(204)[0]
    assert group(314)[0].startswith('[ʧ]') and '[' not in group(317)[0]
    assert group(341)[0:5:2]==['[fi, ﬁ]','[ff, ﬀ]','[ff\U000f011f, ﬄ]']
    assert group(343)[0:3:2]==['[ɟ, ɟ]','[ʝ, ʝ]']
    assert group(353)[0]=='/ʦ, ʣ; ʧ, ʤ/'
    dest=QA/(stem+'-check.tsv')
    save_table(dest,table)
    print(dest.name,len(picked),'groups located in both proofs')


if __name__=='__main__':
    cli=argparse.ArgumentParser(description=__doc__)
    cli.add_argument('folder',type=Path)
    cli.add_argument('--prepare',action='store_true')
    args=cli.parse_args()
    (prepare if args.prepare else check)(args.folder)

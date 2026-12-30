"""Verify chapter 14 plates, label indexes, nasal marks and paraphonic brackets."""
import argparse
from pathlib import Path

import pypdfium2 as pf
import pypdfium2.raw as raw

from check_second_proof import compact, example_table
from check_seventh_proof import prepare
from lo_proof import proof
from wps_proof import WORK, QA, proof_pages
from zh_book import FOURTEENTH, build, fourteen, rows, save_table, unalias
from zh_pdf_font import check_pdf


def check_layout(stem,items,locate,voices):
    dest=WORK/(stem+'-proof.pdf')
    pages=proof_pages(WORK/(stem+'.docx'),dest)
    count,chinese=check_pdf(dest)
    assert count==len(pages) and chinese>0
    positions=[]
    with pf.PdfDocument(dest) as pdf:
        for num,page in enumerate(pdf,1):
            positions.extend(num for _ in page.get_objects(filter=[raw.FPDF_PAGEOBJ_IMAGE]))
            page.close()
    assert len(positions)==12 and positions[-1]==count
    if stem.endswith('-EN'):
        assert positions[1]==positions[2]  # Fig 14.2 and fig 14.3.
    # The explanation of the axes should stay with the blank grid.
    assert all(locate('ZH_'+x.mark)==str(positions[8]) for x in items
               if x.key in ('M2659','M2660','M2663'))
    print(stem,count,'pages,',chinese,'Chinese characters, images on',positions)
    for page,x in zip(positions,(x for x in items if x.images),strict=True):
        assert len(x.images)==1
        assert locate('ZH_'+x.mark)==str(page),(x.key,page)
        if stem.endswith('-EN'):
            assert locate('EN_'+x.mark)==str(page),(x.key,page)
        if x.figure:
            assert compact(x.figure['译注']) in pages[page-1],(x.key,page)
        else:
            assert x.key=='M2672' and x.images[0][0] in fourteen.ORNAMENT_MARKS
        for v in voices.get(x.key,[]):
            assert locate('VOICE14_'+v['编号'])==str(page),(x.key,page,v['编号'])
            assert compact(v['编号']+v['中文']) in pages[page-1]


def verify(folder):
    items=build(FOURTEENTH)
    stem=FOURTEENTH.stem
    voices=fourteen.voice_boxes(items,WORK,rows)
    locations=[]
    for suffix in ('','-EN'):
        locate=proof(folder,stem+suffix)
        check_layout(stem+suffix,items,locate,voices)
        locations.append(locate)
    table,picked=example_table(items,*locations,unalias())
    assert len(picked)==len(table)-1==51
    assert all(s.count('[')==s.count(']') for s in picked.values())
    assert sum(s.startswith('\U000f018d') and s.endswith('\U000f0191') for s in picked.values())==41
    assert sum(s.startswith('\U000f0193') and s.endswith('\U000f0194') for s in picked.values())==5
    assert [c for c in picked['M2647',2] if '\U000f0c11'<=c<='\U000f0c13']==list('\U000f0c11\U000f0c12\U000f0c13')
    assert picked['M2648',3].startswith('\U000f018d\U000f0c10 [') and picked['M2648',3].endswith(']\U000f0191')
    assert picked['M2651',2][1:-1]=='\U000f02f5'*2
    assert picked['M2670',1]=='\U000f0193\U000f0c18\U000f0194'
    assert picked['M2672',1]=='\U000f018d\U000f0b1a\U000f0191'
    save_table(QA/(stem+'-check.tsv'),table)
    print(stem,len(picked),'groups and 65 chart labels matched to original and parallel pages')


if __name__=='__main__':
    cli=argparse.ArgumentParser(description=__doc__)
    cli.add_argument('folder',type=Path)
    cli.add_argument('--prepare',action='store_true')
    args=cli.parse_args()
    if args.prepare:
        prepare(args.folder,FOURTEENTH)
    else:
        verify(args.folder)

"""Prepare and verify the sample, introductory chapters and collected editions."""
from pathlib import Path
import argparse
import shutil

from docx import Document
from pypdf import PdfReader

from check_second_proof import example_table
from lo_proof import check_figures, proof
from wps_proof import QA, WORK, WPS_NAME, contents, qn
from zh_book import COLLECTION, FIRST, SAMPLE, THROUGH_SIX, build, save_table, unalias


def prepare(folder,edition=COLLECTION):
    # LibreOffice ignores w14:ligatures="none" on import. Set its equivalent
    # feature in a disposable export copy only, leaving the DOCX fonts intact.
    staging=folder/'input'
    staging.mkdir(exist_ok=True,parents=True)
    for bilingual in (False,True):
        stem=edition.stem+('-EN' if bilingual else '')
        src=WORK/(stem+'.docx')
        dest=staging/src.name
        assert src.resolve()!=dest.resolve()
        if edition==SAMPLE:
            # No tied sequence in the excerpts.
            shutil.copyfile(src,dest)
            continue
        doc=Document(src)
        count=0
        for p in doc.paragraphs:
            if '/t͡ʃ/' not in p.text:
                continue
            runs=p.runs
            for n,r in enumerate(runs):
                if r.text!='͡':
                    continue
                triple=runs[n-1:n+2]
                assert '/t͡ʃ/' in ''.join(v.text for v in triple)
                for run in triple:
                    assert run.font.name==WPS_NAME
                    for k in ('ascii','hAnsi','eastAsia','cs'):
                        run._r.rPr.rFonts.set(qn('w:'+k),WPS_NAME+':liga=0')
                count+=1
        assert count==1+int(bilingual)
        doc.save(dest)
        assert contents(src)==contents(dest)
        print(dest,count,'tie bars, text and bookmarks unchanged')


def check_links(items,stem,locate):
    pdf=PdfReader(WORK/(stem+'-proof.pdf'))
    by_ref={p.indirect_reference.idnum:n for n,p in enumerate(pdf.pages,1)}
    # Annotation storage order can differ from the vertical order on the page.
    links=[v.get_object() for v in pdf.pages[0]['/Annots']]
    dest=[by_ref[link['/Dest'][0].idnum] for link in sorted(links,key=lambda a:-a['/Rect'][3])]
    prefix='EN_' if stem.endswith('-EN') else 'ZH_'
    heads=[int(locate(prefix+x.mark)) for x in items if x.role=='title']
    assert heads and heads==dest
    print(stem,'contents links',heads)
    cells=[x for x in items if 416<=int(x.key[1:])<=430]
    assert len(cells)==15
    where,={locate(lang+x.mark) for x in cells for lang in {prefix,'ZH_'}}
    assert where.isdecimal()
    print('Figure 2.11 stays together on page',where)


def check(folder,edition=COLLECTION):
    items=build(edition)
    stem=edition.stem
    single=proof(folder,stem)
    dual=proof(folder,stem+'-EN')
    if edition in (COLLECTION,THROUGH_SIX):
        for name,locate in [(stem,single),(stem+'-EN',dual)]:
            check_links(items,name,locate)
            check_figures(items,name,locate)
    table,picked=example_table(items,single,dual,unalias())
    expected={'NPT-ZH':123,'NPT-ZH-0-1':233,'NPT-ZH-0-5':694,'NPT-ZH-0-6':995}
    assert len(picked)==len(table)-1==expected[stem]
    if edition==THROUGH_SIX:
        from check_sixth_proof import verify_sixth
        verify_sixth(picked)
    def group(n):
        return [s for (key,num),s in picked.items() if key==f'F{n}']
    if edition==SAMPLE:
        table[0][3]='原文件页'
        assert {k[0] for k,n in picked}=={'F','M','D'}
    else:
        assert [s for s in group(231) if s.startswith('kọ')]==['kọ','kọ̀','kọ́']
        assert group(271)==['/ʧ̑/','/ʧ/','/t͡ʃ/']
        assert group(280)[:4]==['i̯','u̯','ĭ','ŭ']
    if edition in (COLLECTION,THROUGH_SIX):
        assert picked['F415',7].endswith('\U000f0271]')
        assert len(set(group(466)))==9
        assert group(530)[2::3]==['bàba','bàgōng','\U000f02e5']
        assert group(586)[-2:]==['/ʊu/','[ʊu/μu]']
    else:
        # As in the original WPS editions, retain the uncorrected exports too.
        for name in (stem,stem+'-EN'):
            raw=folder/(name+'.pdf')
            if raw.resolve()!=(WORK/raw.name).resolve():
                shutil.copyfile(raw,WORK/raw.name)
    dest=QA/(stem+'-check.tsv')
    save_table(dest,table)
    print(dest.name,len(picked),'examples located in both proofs')


if __name__=='__main__':
    cli=argparse.ArgumentParser(description=__doc__)
    cli.add_argument('--prepare',action='store_true')
    editions=cli.add_mutually_exclusive_group()
    editions.add_argument('--through-six',dest='edition',action='store_const',const=THROUGH_SIX)
    editions.add_argument('--first',dest='edition',action='store_const',const=FIRST)
    editions.add_argument('--sample',dest='edition',action='store_const',const=SAMPLE)
    cli.set_defaults(edition=COLLECTION)
    cli.add_argument('folder',type=Path)
    args=cli.parse_args()
    if args.prepare:
        prepare(args.folder,args.edition)
    else:
        check(args.folder,args.edition)

"""Check chapter 10's IPA groups, printed lists and their diagram references."""
from pathlib import Path
import argparse

import pypdfium2 as pf
import pypdfium2.raw as raw

from check_second_proof import compact, example_table
from check_seventh_proof import prepare
from lo_proof import proof
from wps_proof import QA, WORK, proof_pages
from zh_book import TENTH, build, rows, save_table, ten, unalias


def check_layout(items,stem,locate):
    path=WORK/(stem+'-proof.pdf')
    pages=proof_pages(WORK/(stem+'.docx'),path)
    positions=[]
    with pf.PdfDocument(path) as pdf:
        for num,page in enumerate(pdf,1):
            positions.extend(num for obj in page.get_objects(filter=[raw.FPDF_PAGEOBJ_IMAGE]))
            page.close()
    marks=[m for x in items for m,*_ in x.images]
    images=dict(zip(marks,positions,strict=True))
    assert len(images)==78
    for x in items:
        if x.role not in ('caption','item') and x.key not in ('M1572','M1751') and not x.images:
            continue
        num=locate('ZH_'+x.mark)
        assert num.isdecimal(),(x.key,num)
        if stem.endswith('-EN'):
            assert locate('EN_'+x.mark)==num,x.key
        if 1572<=int(x.key[1:])<=1577:
            assert images['MAIN_123_larynx']==int(num),x.key
        for i,(mark,*_) in enumerate(x.images):
            assert images[mark]==int(num)+(i if x.key=='M939' else 0),(x.key,mark,num,images[mark])
        if x.figure:
            assert compact(x.figure['译注']) in pages[int(num)-1],x.key
        if x.note:
            assert compact(x.note) in pages[int(num)-1],x.key
    print(stem,len(pages),'pages, all captions, list pairs and shared diagrams verified')
    return images


def verify(items,single,dual):
    stem=TENTH.stem
    zh=check_layout(items,stem,single)
    en=check_layout(items,stem+'-EN',dual)
    table,picked=example_table(items,single,dual,unalias())
    assert len(picked)==len(table)-1==1949
    assert sum(len(x.spans) for x in items if x.role=='item')==1621
    # In row 47 of §10.2.2, opposite bracket errors cancel across the tab.
    uneven=[(key,n) for (key,n),v in picked.items() if v.count('[')!=v.count(']')]
    assert uneven==[('M1003',1),('M1003',2),('M1066',1),('M1067',1),('M1068',1),
                    ('M1069',1),('M1378',2),('M1379',3),('M1507',1),('M1508',1)]
    assert picked['M1458',3]=='['+''.join(map(chr,range(0x105800,0x105804)))+']'
    assert picked['M1458',6]=='[\U00105804]'
    save_table(QA/(stem+'-check.tsv'),table)
    refs=ten.references(items,WORK,rows)
    pairs=[['小节','段落','原文书签','清单号','图号','图内号','图版书签','中文条目页','中文图页',
            '对读条目页','对读图页','图内符号范围（左、上、宽、高，百分比）']]
    for x in items:
        if x.key in refs:
            ref=refs[x.key]
            m=ref['mark']
            pairs.append([ref['section'],x.key,x.mark,ref['entry'],ref['figure'],ref['number'],m,
                          single('ZH_'+x.mark),zh[m],dual('EN_'+x.mark),en[m],ref['box']])
    save_table(QA/(stem+'-links.tsv'),pairs)
    print(stem,len(picked),'groups and',len(refs),'diagram correspondences verified')


if __name__=='__main__':
    cli=argparse.ArgumentParser(description=__doc__)
    cli.add_argument('folder',type=Path)
    cli.add_argument('--prepare',action='store_true')
    args=cli.parse_args()
    if args.prepare:
        prepare(args.folder,TENTH)
    else:
        verify(build(TENTH),proof(args.folder,TENTH.stem),proof(args.folder,TENTH.stem+'-EN'))

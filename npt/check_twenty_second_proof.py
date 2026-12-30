"""Verify the 44-page source against both chapter 22 print editions."""
import argparse
from pathlib import Path

from docx import Document
from pypdf import PdfReader
import pypdfium2 as pf
import pypdfium2.raw as raw

from check_second_proof import example_table
from check_seventh_proof import prepare
from lo_proof import proof
from wps_proof import WORK, QA
from zh_book import TWENTY_SECOND, build, twenty_two, save_table, unalias
from zh_pdf_font import check_pdf


def layout(stem,items,locate):
    toc,table=Document(WORK/(stem+'.docx')).tables
    assert len(toc.rows)==28 and len(toc.columns)==3
    assert (len(table.rows),len(table.columns))==(20,6)
    assert {i for i,c in enumerate(table._cells,89) if not c.text}==twenty_two.EMPTY
    page,={locate('ZH_'+x.mark) for x in items if x.role=='cell'}
    assert page.isdecimal()
    dest=WORK/(stem+'-proof.pdf')
    count,chinese=check_pdf(dest)
    assert chinese>0
    pdf=PdfReader(dest)
    links=sorted((obj.get_object() for obj in pdf.pages[0]['/Annots']),
                 key=lambda a:(a['/Rect'][0],-a['/Rect'][1]))
    lang='EN_' if stem.endswith('-EN') else 'ZH_'
    sections=[x for x in items if x.role=='section']
    assert len(links)==len(sections)==84
    for link,item in zip(links,sections,strict=True):
        assert link['/Subtype']=='/Link'
        actual=pdf.get_page_number(link['/Dest'][0].get_object())+1
        assert str(actual)==locate(lang+item.mark),(item.key,actual,locate(lang+item.mark))
    assert all(locate('ZH_'+x.mark)==locate('EN_'+x.mark) for x in items
               if stem.endswith('-EN') and x.role!='cell')
    image_pages=[]
    with pf.PdfDocument(dest) as pdf:
        assert count==len(pdf)
        for n,pg in enumerate(pdf,1):
            image_pages.extend(n for _ in pg.get_objects(filter=[raw.FPDF_PAGEOBJ_IMAGE]))
            pg.close()
    print(stem,count,'pages,',chinese,'Chinese characters, 84 links, Greek alphabet on page',page)
    assert len(image_pages)==94
    index=0
    mapping=[]
    for x in items:
        if x.images:
            anchor=locate('ZH_'+x.mark)
            pages=image_pages[index:index+len(x.images)]
            assert {int(anchor)}==set(pages),(x.key,anchor,pages)
            mapping.extend((x.key,mark,anchor,p) for (mark,*_),p in zip(x.images,pages,strict=True))
            index+=len(pages)
    assert index==len(image_pages)
    return mapping


def verify(folder):
    items=build(TWENTY_SECOND)
    stem=TWENTY_SECOND.stem
    locations=[]
    plates=[]
    for suffix in ('','-EN'):
        locate=proof(folder,stem+suffix)
        plates.append(layout(stem+suffix,items,locate))
        locations.append(locate)
    index=[['段落','图版书签','中文正文页','中文图页','对读正文页','对读图页']]
    for a,b in zip(*plates,strict=True):
        assert a[:2]==b[:2]
        index.append([*a,*b[2:]])
    save_table(QA/(stem+'-plates.tsv'),index)
    table,picked=example_table(items,*locations,unalias())
    assert len(picked)==len(table)-1==781
    assert {k for k,n in picked if 89<=int(k[1:])<=208}=={
        f'D{i}' for i in range(89,208) if i not in twenty_two.EMPTY}
    assert {k for k,n in picked if 294<=int(k[1:])<=299}=={'D294','D296','D299'}
    assert picked['D301',4]!=picked['D301',5]
    save_table(QA/(stem+'-check.tsv'),table)
    print(stem,len(picked),'groups checked against both editions and the WPS master')


if __name__=='__main__':
    cli=argparse.ArgumentParser(description=__doc__)
    cli.add_argument('folder',type=Path)
    cli.add_argument('--prepare',action='store_true')
    args=cli.parse_args()
    if args.prepare:
        prepare(args.folder,TWENTY_SECOND)
    else:
        verify(args.folder)

"""Check the FIRST WPS proof and write a local, position-based index for chapter 1."""
from collections import Counter
import csv
import sqlite3
from unicodedata import category

from wps_proof import WORK, QA, audit_pdf, contents


# Each value is specific to these printed pages. Do not apply to copied letters.
CASES = {
    201: ('Ç', 121, '›', '右引号'),
    333: ('é', 7, 'Ch', '章号连字'),
    350: ('\x60', 2, '∅', '零'),
    458: ('X', 2, '', '结合前后字形和位置判断弧的跨度'),
    459: ('c', 2, 'ʧ', '单字母'),
    460: ('é', 17, 'V', '元音类别符号'),
    485: ('i', 1, 'i\u032f', '下弧'),
    486: ('u', 1, 'u\u032f', '下弧'),
    487: ('¤', 1, 'ĭ', '上弧'),
    488: ('¨', 1, 'ŭ', '上弧'),
    489: ('é', 2, 'é', '术语中的重音字母'),
}
ARCS = {(23,1324):'ʧ\u0311', (23,1427):'t\u0361ʃ'}


def check():
    stem=WORK/'NPT-First.docx'
    master=contents(stem)
    assert master==contents(WORK/'NPT-First-WPS.docx')
    proof=audit_pdf(stem,WORK/'NPT-First-WPS.pdf')
    with (WORK/'NPT-First.tsv').open(encoding='utf-8-sig',newline='') as f:
        records=list(csv.DictReader(f,delimiter='\t'))
    sample=[r for r in records if r['bookmark'] and 11<=int(r['pdf_page'])<=26]
    assert [r['text'].split()[0] for r in sample if r['role']=='section']==[
        f'1.{n}.' for n in range(1,20)]
    assert len(sample)==689 and len({r['docx_paragraph'] for r in sample})==94
    start=master[1].index(sample[0]['bookmark'])
    assert master[1][start:start+len(sample)]==[r['bookmark'] for r in sample]
    body=''.join(''.join(r['text'].split()) for r in sample)
    assert len(body)==44066 and body==''.join(proof[10:26])
    private=Counter(c for c in body if category(c)=='Co')
    assert len(private)==44 and sum(private.values())==96
    for mark,example in [('FIRST_25_989','[Ch]'),('FIRST_23_1383','/ʧ/'),
                         ('FIRST_26_2603','[\ue4fd, ʝ, ɰ, \ue539, ɥ, \ue503]'),
                         ('FIRST_43_1699','\U000f018d\U000f0198\U000f0191')]:
        line,=[r['text'] for r in records if r['bookmark']==mark]
        assert example in line and ''.join(line.split()) in ''.join(proof)
    query="""SELECT o.page,o.seq,s.sid,s.raw,s.subset,s.obj,s.code
             FROM occurrences o JOIN slots s USING(uid)
             WHERE o.doc=0 AND o.page BETWEEN 11 AND 26
               AND (s.raw IN ('Ç','é') OR s.sid IN ({})) ORDER BY o.page,o.seq"""
    with sqlite3.connect((WORK/'pages.sqlite').as_uri()+'?mode=ro',uri=True) as db:
        hits=list(db.execute(query.format(','.join('?' for _ in CASES)),tuple(CASES)))
    assert Counter(h[2] for h in hits)=={k:v[1] for k,v in CASES.items()}
    table=[]
    for page,seq,sid,raw,font,obj,code in hits:
        copy,_,text,note=CASES[sid]
        assert copy==raw
        if sid==458:
            text=ARCS[page,seq]
        row,=[r for r in sample if int(r['pdf_page'])==page
              and int(r['first_seq'])<=seq<=int(r['last_seq'])]
        assert text in row['text'],(page,seq,sid)
        table.append([page,seq,sid,font,obj,code,raw,text,note,row['bookmark'],row['text']])
    QA.mkdir(exist_ok=True)
    dest=QA/'FIRST-01-check.tsv'
    with dest.open('w',encoding='utf-8-sig',newline='') as f:
        out=csv.writer(f,delimiter='\t',lineterminator='\n')
        out.writerow(['原页','绘制序号','字形编号','原字体','字体对象号','原字符码','提取值',
                      '转写或组合','说明','书签','英文所在行'])
        out.writerows(table)
    print(dest.name,len(table),'locations,',len(sample),'bookmarks,',len(body),'characters')


if __name__=='__main__':
    check()

"""Locate actual paints in their page context. No inferred reading order."""
import argparse,sqlite3
from PIL import ImageDraw
import pypdfium2 as pdfium
from plan import check_books,WORK,PDFS,u

def main():
    arg=argparse.ArgumentParser(description=__doc__)
    arg.add_argument('doc',type=int,choices=range(4))
    arg.add_argument('page',type=int,help='1-based physical PDF page')
    group=arg.add_mutually_exclusive_group(required=True)
    group.add_argument('--seq',type=int)
    group.add_argument('--shape',type=int)
    group.add_argument('--raw',help='pdfminer extraction, e.g. Ç')
    group.add_argument('--slot',type=int)
    args=arg.parse_args()
    check_books()
    field,value=next((k,v) for k,v in (('seq',args.seq),('sid',args.shape),('raw',args.raw),('uid',args.slot)) if v is not None)
    with sqlite3.connect(WORK/'pages.sqlite') as db:
        db.row_factory=sqlite3.Row
        results=db.execute('select * from evidence where doc=? and page=? and '+field+'=? order by seq',
                           (args.doc,args.page,value)).fetchall()
        readings={r['seq']:r for r in db.execute('''select rp.seq,r.* from reading_parts rp
            join readings r on r.id=rp.reading_id where rp.doc=? and rp.page=?''',(args.doc,args.page))}
    if not results:raise SystemExit('No matching paint on that page.')
    doc=pdfium.PdfDocument(PDFS[args.doc]);page=doc[args.page-1]
    scale=2.5
    bmp=page.render(scale=scale)
    im=bmp.to_pil().convert('RGB');pen=ImageDraw.Draw(im)
    height=page.get_height()
    for row in results:
        print(f"seq={row['seq']}  slot={row['uid']}  #{row['sid']}  {row['subset']} obj={row['obj']} "
              f"0x{row['code']:02X}  raw={ascii(row['raw'])}  xy=({row['x']},{row['y']}) "
              f"display={u(row['cp']) or '-'}  {row['status']}  source={row['source'] or '-'}")
        if row['seq'] in readings:
            ref=readings[row['seq']]
            print(f"  {ref['reference']} / {ref['label']} [{ref['kind']}] group={ref['paint_seq']} "
                  f"input={ref['input_codes'] or '-'} {ref['features']} {ref['note']}  reading.html#r{ref['id']}")
        # Mark the literal baseline origin, not a guessed character boundary.
        x=round(row['x']*scale);y=round((height-row['y'])*scale)
        pen.polygon([(x,y+2),(x-7,y+15),(x+7,y+15)],fill='#cd3810')
    dest=WORK/f"page-{args.doc}-{args.page}-{field}-{results[0]['seq']}.png"
    im.save(dest)
    bmp.close();page.close();doc.close()
    print(len(results),'paint(s). Red triangles indicate baseline origins.',dest)
if __name__=='__main__':main()

"""Local side-by-side lookup, with the numbered orograms rendered in place."""
from html import escape
import base64,io
from plan import OUT,WORK,u
from stops import CHECKS

# Left and top of the grid on each plate, in page points from the top left.
# Column and row are calculated from the painted positions, never from number - 1.
GRID={'10.3.1':(76,104),'10.3.2':(65,313),'10.3.3':(76,105),'10.3.4':(72,480),
      '10.4.1':(76,101),'10.4.2':(65,334),'10.4.3':(76,385),'10.4.4':(76,658),
      '10.4.5':(65,195),'10.4.6':(65,514),'10.4.7':(76,103),'10.4.8':(76,345),
      '10.4.9':(76,605),'10.4.10':(59,218)}

def orogram(item,r):
    ref=item['section']
    num=int(item['figure_no'])
    left,top=GRID[ref]
    col=round((r['x']-left-8)/116.4)
    assert 0<=col<=3
    left+=col*116.4
    if ref=='10.3.3':
        height=86
    else:
        height=44
        row=round((842-r['y']-top-36)/44.55)
        top+=row*44.55
        if ref=='10.4.10' and num==111:top=277
    return min(left,r['x']-2),top-1.5,left+115,max(top+height-1.5,842-r['y']+4.5)

def data_uri(im,box,scale):
    clip=im.crop(tuple(round(v*scale) for v in box))
    buf=io.BytesIO()
    clip.save(buf,format='PNG')
    return base64.b64encode(buf.getvalue()).decode('ascii')

def collect(pics,items,by,pg,im,scale):
    for item in items:
        key=(item['section'],int(item['list_no']))
        for name in ('list','figure'):
            if int(item[name+'_page'])!=pg:continue
            q=int(item[name+'_seq'].split()[0]);r=by[pg,q]
            if name=='figure':
                box=orogram(item,r)
                for seq in item['figure_seq'].split():
                    g=by[pg,int(seq)]
                    assert box[0]<g['x']<box[2] and box[1]<842-g['y']<box[3],(key,box,dict(g))
            else:
                # Include the brackets and any alternate transcription. Clip to one
                # line of type so other entries never look like part of this one.
                line=[by[pg,int(z)] for f in ('list_seq','alternate_seq','simple_seq') for z in item[f].split()]
                x=min(g['x'] for g in line)
                x2=max(g['x'] for g in line)
                y=842-r['y']
                box=(x-10,y-10.5,max(x+87,x2+21),y+4.1)
            pics[key,name]=data_uri(im,box,scale)

def index(items,pics,by,p):
    assert len(pics)==384
    cards=[];links=[]
    for item in items:
        ref=item['section'];n=int(item['list_no']);key=ref,n
        lp=int(item['list_page']);fp=int(item['figure_page'])
        m=int(item['figure_no'])
        if item['position']=='1':
            links.append(f'<option value="{ref}">§{ref}　{escape(item["label"].split(" · ")[-1])}</option>')
        def link(field):
            pg=fp if field=='figure' else lp
            q=int(item[field+'_seq'].split()[0])
            return 'reading.html#r'+str(by[pg,q]['reading_id'])
        def block(field,name):
            sids=list(map(int,item[field+'_sid'].split()))
            if not sids:return ''
            cps=[p.rows[s]['cp'] for s in sids]
            chars=' '.join(chr(cp) for cp in cps)
            ids=' '.join('#'+str(s) for s in sids)
            codes=' '.join(u(cp) for cp in cps)
            return f'<div class="sample"><a href="{link(field)}">{name}</a><div class="font">{escape(chars)}</div><code>{ids}<br>{codes}</code></div>'
        match=item['figure_matches']
        desc=CHECKS.get(key,'')
        tags=''.join(block(f,nm) for f,nm in [('list','主符号'),('alternate','双点' if ref=='10.3.4' else '另写'),('simple','简记')])
        flag={'主符号':'主符号相同','另写':'与另写相同','待核':'待复核'}[match]
        cards.append(f'''<article id="s{ref}-{n}" data-sec="{ref}" data-status="{match}">
<div class="place"><small>§{ref}　/　{n:02}</small><h2>{escape(item["label"])}</h2><b>{flag}</b><p>{desc}</p></div>
<div><a href="{link('list')}">正文 {n:02}　·　PDF {lp}</a>
<img class="list" alt="正文 {n:02}" src="data:image/png;base64,{pics[key,'list']}">{tags}</div>
<div><a href="{link('figure')}">配图 {m:02}　·　PDF {fp}</a>
<img alt="配图 {m:02}" src="data:image/png;base64,{pics[key,'figure']}">{block('figure','图中')}</div>
</article>''')
    header='''<header><small>SIMONCANI NPT　/　0.180　　　 <a href="reading.html">逐处核对</a>　　 <a href="stop-forms.png">新增字形校样</a></small>
<h1>塞音与塞擦音的 192 组图文对照</h1>
<p>黑色为正文与发音图的原页局部。绿色用内嵌字体试排，点击标签可查完整上下文。字形间的空格用来分隔清浊两项。私用码只适用于本项目。</p>
<p>按小节和原编号配对。180 组主符号相同，6 组配图与正文另写相同，另有 6 组待复核。§10.4.3 起两边编号不同，保留印出的数字。</p></header>
'''
    save_index('stops', '塞音与塞擦音对照', header, links, cards)

def save_index(name,title,header,links,cards,options=''):
    text=(OUT/'stops.template.html').read_text('utf8')
    text=text.replace('@@HEADER@@',header).replace('@@TITLE@@',title).replace('@@OPTIONS@@',options)
    font=base64.b64encode((OUT/'SimonCani-NPT.otf').read_bytes()).decode('ascii')
    text=text.replace('@@FONT@@',font).replace('@@SECTIONS@@',''.join(links)).replace('@@CARDS@@','\n'.join(cards))
    (WORK/(name+'.html')).write_text(text,encoding='utf8')

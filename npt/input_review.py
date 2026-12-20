"""Reviewed inputs in the MAIN ledger, keeping ink apart from semantics."""
from collections import Counter
from PIL import Image,ImageDraw,ImageFont
from plan import OUT,u
from catalog import tsv,packed
from input_plan import SELECTED,decide
from reading import codes
from input_checks import compare

TASKS={
    '例词':'核对词内音标与断行', '部件组':'核对部件顺序与组合方式',
    '附标叠印':'核对叠印位置', '下标组':'核对叠印位置',
    '仅定位':'结合正文确定用法', '例组':'结合正文确定用法',
    '示意图':'保留图示、留白或省略', '省略':'保留图示、留白或省略', '副语音':'保留图示、留白或省略',
    '类别符号':'保留字号和基线', '时长':'保留字号和基线', '重音':'保留字号和基线',
}


def segments(group):
    """Only MAIN 86, §9.27 spans two baselines at opposite page margins."""
    if group[0]['reading_id']==2842:
        assert [(r['page'],r['seq']) for r in group]==[(86,i) for i in range(2359,2369)]
        assert group[2]['sid']==166 and group[2]['x']-group[3]['x']>440
        assert group[2]['y']-group[3]['y']>15
        return [group[:3],group[3:]]
    assert max(r['x'] for r in group)-min(r['x'] for r in group)<110
    return [group]


def export(p,rows,parts):
    todo=[];positions=[];inputs={}
    compare(p,parts)
    for r in rows:
        if r['id'] not in SELECTED:continue
        assert r['shapes_in_NPT']
        rid=r['id']
        group=parts[rid]
        task=TASKS[r['kind']]
        runs=segments(group)
        item=decide(p,rid,[a['sid'] for a in group],r['label'],r['note'])
        assert (r['input_codes'],r['features'],r['label'],r['note'])==(codes(item.text),item.feature,item.label,item.note)
        inputs[rid]=item
        todo.append([rid,task,r['reference'],r['kind'],r['label'],r['doc'],r['page'],r['printed_page'],
                     len(runs),r['paint_seq'],r['shape_ids'],r['shape_codes'],r['note'],'work/reading.html#r'+str(rid),
                     item.mode,codes(item.text),item.feature,codes(item.word),item.text,item.word])
        assert packed(u(i['cp']) for i in group)==r['shape_codes']
        for line,run in enumerate(runs,1):
            for item in run:
                assert not item['rotated']
                positions.append([rid,line,item['part'],item['doc'],item['page'],item['seq'],item['sid'],
                                  u(item['cp']),item['uid'],item['obj'],f"0x{item['code']:02X}",
                                  item['x'],item['y'],item['em']])
    assert len(todo)==244 and len(positions)==943 and len({r[6] for r in positions})==203
    tsv('input-review','reading_id task reference kind label doc page printed_page segments paint_seq shape_ids display_codes note proof mode input_codes features word_codes input_text word_text',todo)
    tsv('input-parts','reading_id segment part doc page seq shape_id display_code slot_id font_object byte x_pt y_pt em_pt',positions)
    print('Input review',len(todo),'items,',len(positions),'paints',Counter(r[14] for r in todo))
    return inputs


def render(p,group,pixels,k,height,fonts):
    """Reposition individual glyphs. This makes no choice of Word input."""
    strips=[]
    for run in segments(group):
        points=[(r['x']+v[-2]*r['em']/1000,height-r['y']-v[-1]*r['em']/1000)
                for r in run for _,v in p.shapes[r['sid']]['ops']]
        xx,yy=zip(*points)
        cx,cy=(min(xx)+max(xx))/2,(min(yy)+max(yy))/2
        hh=max(10,(max(yy)-min(yy))/2+4,(max(xx)-min(xx)+6)/10)
        left,top=round((cx-hh*5)*k),round((cy-hh)*k)
        w,h=round(hh*10*k),round(hh*2*k)
        original=pixels.crop((left,top,left+w,top+h)).convert('RGB')
        sample=Image.new('RGB',(w,h),'white')
        pen=ImageDraw.Draw(sample)
        for r in run:
            size=round(r['em']*k)
            if size not in fonts:
                fonts[size]=ImageFont.truetype(str(OUT/'SimonCani-NPT.otf'),size,layout_engine=ImageFont.Layout.BASIC)
            pen.text((round(r['x']*k)-left,round((height-r['y'])*k)-top),chr(r['cp']),
                     font=fonts[size],anchor='ls',fill='#006354')
        assert sample.getextrema()[0][0]<200 and original.getextrema()[0][0]<200
        for out in (original,sample):
            marker=ImageDraw.Draw(out)
            for a,b in [(0,10),(h-1,h-11)]:
                marker.polygon([(w//2-7,a),(w//2+7,a),(w//2,b)],fill='#b24623')
        strips.append((original,sample))
    if len(strips)==1:return strips[0]
    width=max(pair[0].width for pair in strips)
    result=[]
    for side in (0,1):
        out=Image.new('RGB',(width,sum(pair[0].height for pair in strips)+4),'#e6eeeb')
        y=0
        for pair in strips:
            part=pair[side]
            out.paste(part,((width-part.width)//2,y))
            y+=part.height+4
        result.append(out)
    return result

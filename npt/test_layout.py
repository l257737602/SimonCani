"""Exercise the compiled font with HarfBuzz itself, including substituted outlines."""
from pathlib import Path
import sys,os,ctypes as ct,ctypes.util
OUT=Path(__file__).resolve().parent
P=ct.c_void_p;I=ct.c_int;U=ct.c_uint;S=ct.c_char_p
class Info(ct.Structure):
    _fields_=[('gid',U),('mask',U),('cluster',U),('var1',U),('var2',U)]
class Pos(ct.Structure):
    _fields_=[('ax',I),('ay',I),('x',I),('y',I),('var',I)]
class Extent(ct.Structure):
    _fields_=[('x',I),('y',I),('width',I),('height',I)]
class Feature(ct.Structure):
    _fields_=[('tag',U),('value',U),('start',U),('end',U)]
lib=ct.CDLL(os.environ.get('HB_LIBRARY') or ct.util.find_library('harfbuzz') or 'libharfbuzz-0.dll',**({'winmode':0} if os.name=='nt' else {}))
def bind(name,out,*args):
    f=getattr(lib,'hb_'+name);f.restype=out;f.argtypes=list(args);return f
blob=bind('blob_create',P,S,U,I,P,P)
face=bind('face_create',P,P,U)
font=bind('font_create',P,P)
configure=bind('ot_font_set_funcs',None,P)
buf=bind('buffer_create',P)
add=bind('buffer_add_utf8',None,P,S,I,U,I)
guess=bind('buffer_guess_segment_properties',None,P)
shape=bind('shape',None,P,P,ct.POINTER(Feature),U)
infos=bind('buffer_get_glyph_infos',ct.POINTER(Info),P,ct.POINTER(U))
positions=bind('buffer_get_glyph_positions',ct.POINTER(Pos),P,ct.POINTER(U))
extents=bind('font_get_glyph_extents',I,P,U,ct.POINTER(Extent))
parse=bind('feature_from_string',I,S,I,ct.POINTER(Feature))
done=bind('buffer_destroy',None,P)
def run(f,s,features=()):
    b=buf();txt=s.encode('utf8')
    add(b,txt,len(txt),0,len(txt));guess(b)
    fs=(Feature*len(features))()
    for i,tag in enumerate(features):assert parse(tag.encode(),-1,ct.byref(fs[i]))
    shape(f,b,fs,len(fs));n=U()
    ii=infos(b,ct.byref(n));pp=positions(b,ct.byref(n))
    out=[];x=0
    for i in range(n.value):
        gid=ii[i].gid;pos=pp[i];e=Extent()
        extents(f,gid,ct.byref(e))
        left=x+pos.x+e.x;top=pos.y+e.y
        out.append((gid,pos.ax,left,top+e.height,left+e.width,top))
        x+=pos.ax
    done(b);return out
def check_print(check):
    import csv,unicodedata
    from collections import Counter,defaultdict

    def read(name):
        with (OUT/(name+'.tsv')).open(encoding='utf-8-sig') as fp:
            return list(csv.DictReader(fp,delimiter='\t'))
    def codes(s):
        return ' '.join('U+%04X'%ord(c) for c in s)

    # Check both the raw PDF identities and the independently assigned inputs.
    forms=read('print-forms')
    slots=read('print-slots')
    assert len(forms)==len({r['shape_id'] for r in forms})==434
    assert len(slots)==len({(r['doc'],r['font_object'],r['byte']) for r in slots})==2188
    counts=Counter()
    different=Counter()
    for r in slots:
        counts[r['shape_id']]+=int(r['paints'])
        if r['extracted_as']!=r['text_codes']:
            different[r['shape_id']]+=int(r['paints'])
    assert sum(counts.values())==200551
    tagged=0
    gids=set()
    for r in forms:
        sid=r['shape_id']
        assert counts[sid]==int(r['paints']) and different[sid]==int(r['different_paints'])
        assert codes(r['text'])==r['text_codes']
        if not r['display_code']:
            assert r['style']=='封面' and len(r['text'])==1 and not r['feature']
            continue
        cp=int(r['display_code'][2:],16)
        direct=check(chr(cp))
        (gid,width,x0,y0,x1,y1),=direct
        assert int(r['width'])==width and x1>x0 and y1>y0 and float(r['dice_500'])>.93,sid
        gids.add(gid)
        if r['feature']:
            tagged+=1
            assert check(r['text'],r['feature'])==direct!=check(r['text']),sid
        elif cp<0xe000:
            assert r['text']==chr(cp),sid
    assert gids==set(range(3004,3350)) and tagged==272
    assert {check(c)[0][0] for c in 'ἎἆἰῶὠὢἈ'}==set(range(3350,3357))
    assert check('β')!=check('β','ss09=1')
    for word in ['fall','dog','play','tomorrow']:
        styles=[check(word,'ss%d=1'%i) for i in range(11,15)]
        assert len({tuple(run) for run in styles+[check(word)]})==5

    parts=read('script-parts')
    grouped=defaultdict(list)
    for r in parts:grouped[r['example_id']].append(r)
    assert len(parts)==len({(r['doc'],r['page'],r['seq']) for r in parts})==445
    assert [(r['example_id'],r['seq'],r['shape_id']) for r in parts if r['role']=='line-end']==[('22A-21-659','665','3115')]
    examples=read('script-examples')
    assert len(examples)==len(grouped)==180
    assert Counter(r['kind'] for r in examples)=={'文字':162,'独立附标':10,'混排':4,'待核':2,'合写':1,'跨行':1}
    spellings={}
    for r in examples:
        key=r['example_id']
        source=grouped[key]
        assert ' '.join(v['seq'] for v in source)==r['paint_seq']
        assert ' '.join(v['shape_id'] for v in source)==r['shape_ids']
        text,direct=r['text'],r['word_text']
        spellings[key]=text
        assert codes(text)==r['text_codes'] and codes(direct)==r['word_codes']
        shaped=check(direct)
        assert len(shaped)==len(direct)>0
        if r['kind'] in ('混排','独立附标'):
            assert not r['features'] and codes(direct)==' '.join(v['display_code'] for v in source)
            continue
        for form in ['NFC','NFD']:
            assert check(unicodedata.normalize(form,text),*r['features'].split())==shaped,(key,form)
    assert len(spellings)==180
    for key,value in [('22A-21-659','δίφθογγος'),('22A-20-160','σ/-ς'),('22A-20-358','γν-'),
                      ('22A-20-1517','Ἆι'),('22A-21-128','βιός'),('22A-21-169','βίος'),
                      ('MAIN-172-660','Петр'),('FIRST-59-1886','нет')]:
        assert spellings[key]==value,key
    print('346 print forms, 88 cover styles, ss09-20, 445 paints and 166 NFC/NFD comparisons OK')

def proof(path):
    dat=path.read_bytes();bl=blob(dat,len(dat),0,None,None)
    fc=face(bl,0);f=font(fc);configure(f)
    def check(s,*feat):
        a=run(f,s,feat)
        assert all(g[0] for g in a),(s,a)
        return a
    if '--verbose' in sys.argv:
        for t in ['ã','ĩ','õ','ũ','ɡ̃','t͡ʃ','p͡f','ɑ̃̇','n̥','i̥','o̝','u̥','õ̥','ʃ','ɭ','ʓ','ɯ᪹','j̊','e͡o','a͜i','ɑ˥˧˩','ɡ͡ɣ','ʄ']:
            print(ascii(t),check(t))
    for t in ['t͡ʃ','d͡ʒ','t͡s','d͡z','t͡θ','p͡f','ɡ͡ɣ','ɡ͡ʁ','k͡x','b͡v','ɯ᪹','s̢','z̢','j̊']:
        assert len(check(t))==1,(t,check(t))
    for t in ['Ch','cf','fig','ie']:
        assert len(check(t))==len(t)
        assert len(check(t,'dlig=1'))==1
    for t in ['ã','ĩ','ẽ','õ','ũ','ɡ̃','ɭ̃','ɯ̃','ɔ̃','ɑ̃','ə̃','ʊ̃','ɤ̃','ʌ̃','ɛ̃']:
        a=check(t);assert len(a)==2 and a[1][1]==0 and a[1][3]>a[0][5],(t,a)
        assert abs(a[1][2]+a[1][4]-a[0][2]-a[0][4])<152,(t,a)
    for t in ['n̥','o̝','u̥','ŋ̥','ɯ̥','ə̥','ʌ̥','a\u0359','a\u0333']:
        a=check(t);assert len(a)==2 and a[1][1]==0 and a[1][5]<a[0][3],(t,a)
    a=check('ɑ̃̇');assert len(a)==3 and a[2][3]>a[1][5],a
    a=check('ɑ̥̩');assert len(a)==3 and a[2][5]<a[1][3],a
    a=check('õ̥');assert len(a)==3 and a[1][5]<a[0][3] and a[2][3]>a[0][5],a
    a=check('t\u031a');assert a[1][1]==0 and a[1][2]>a[0][4],a
    assert sum(g[1] for g in check('AV'))<sum(g[1] for g in check('AV','kern=0'))
    for t in ['ɓɗʄɠʛ','˥˦˧˨˩','ⱱɭʟʍɧʡɮ','ǀǁǂǃʘ','‹›','ꜛꜜ‿','\U000f014d','\ue8fb','\U000f0b90']:
        assert len(check(t))==len(t)
    assert check('\ue8fa')==check('\U000f03d9')
    assert check('\ue8fa')!=check('\ue8fb')
    for t in ['ts','dz','tʃ','dʒ','fi','fl','ff','ffi','ffl']:
        assert len(check(t))==len(t),(t,check(t))
    for mono,pair in zip('ʦʣʧʤ',['ts','dz','tʃ','dʒ']):
        tied=pair[0]+'\u0361'+pair[1]
        assert len(check(mono))==1 and len(check(tied,'liga=0'))==3
        assert len(check(tied))==1
    for t in ['o'+chr(c) for c in range(0x1dc4,0x1dca)]:
        a=check(t);assert len(a)==2 and a[1][1]==0 and a[1][3]>a[0][5],(t,a)
    import json
    chart=json.loads((OUT.parent/'NPT-proof'/'SimonCani-NPT-map.json').read_text(encoding='utf8'))
    import csv
    with (OUT/'vowels.tsv').open(encoding='utf-8-sig') as fp:
        chart8=list(csv.DictReader(fp,delimiter='\t'))
    assert len(chart8)==60 and sum(bool(r['half_sid']) for r in chart8)==30
    for row in chart8:
        if not row['half_sid']:continue
        t=chr(int(row['input_code'][2:],16))+'\u032e'
        raw=check(t)
        special=check(t,'ss01=1')
        direct=check(chr(int(row['half_shape_code'][2:],16)))
        assert len(raw)==2 and raw[1][1]==0,(row['slot'],raw)
        assert len(special)==1 and special==direct,(row['slot'],special,direct)
        # F3 has 524 units upstream and 522 in the book and the SFD donor.
        delta=-2 if row['slot']=='F3' else 0
        assert special[0][1]-raw[0][1]==delta,(row['slot'],special,raw)
        assert raw[1][5]<raw[0][3],(row['slot'],raw)
        if row['slot']=='A1':assert special[0][5]>raw[0][5]
        else:assert special[0][3]<raw[0][3]
    import unicodedata
    with (OUT/'readings.tsv').open(encoding='utf-8-sig') as fp:
        ledger=list(csv.DictReader(fp,delimiter='\t'))
    # Every new source-specific address must survive supplementary-plane
    # shaping, with its assigned advance and non-empty ink in both fonts.
    with (OUT/'series-forms.tsv').open(encoding='utf-8-sig') as fp:
        forms=list(csv.DictReader(fp,delimiter='\t'))
    ids=set()
    assert len(forms)==186
    for item in forms:
        code=int(item['shape_code'][2:],16)
        assert code==0xf0000+int(item['shape_id'])
        glyphs=check(chr(code))
        assert len(glyphs)==1,(code,glyphs)
        gid,advance,x0,y0,x1,y1=glyphs[0]
        assert advance==int(item['width']) and x1>x0 and y1>y0,(item,glyphs)
        ids.add(gid)
    assert len(ids)==len(forms)
    print(len(ids),'new addresses with distinct glyphs, ink and verified advances')
    with (OUT/'phonic-forms.tsv').open(encoding='utf-8-sig') as fp:
        additions=list(csv.DictReader(fp,delimiter='\t'))
    assert len(additions)==50
    phonic_ids=set()
    for item in additions:
        sid=int(item['shape_id'])
        cp=int(item['shape_code'][2:],16)
        assert cp==0xf0000+sid and float(item['dice_500'])>=.96
        (gid,advance,x0,y0,x1,y1),=check(chr(cp))
        assert gid not in ids and advance==int(item['width'])
        assert x1>x0 and y1>y0
        phonic_ids.add(gid)
    assert len(phonic_ids)==len(additions)
    with (OUT/'finished-forms.tsv').open(encoding='utf-8-sig') as fp:
        new=list(csv.DictReader(fp,delimiter='\t'))
    assert len(new)==93 and len({r['shape_id'] for r in new})==93
    assert sum(int(r['occurrences']) for r in new)==171
    new_ids=set()
    for item in new:
        cp=int(item['shape_code'][2:],16)
        assert cp==0xf0000+int(item['shape_id']) and float(item['dice_500'])>=.95
        (gid,advance,x0,y0,x1,y1),=check(chr(cp))
        assert gid not in ids|phonic_ids and advance==int(item['width'])
        assert x1>x0 and y1>y0
        new_ids.add(gid)
    assert len(new_ids)==93
    if path.name=='SimonCani-NPT.otf':
        assert new_ids==set(range(2481,2574))
    assert all(r['kind']!='仅校样' for r in ledger)
    assert all(r['shapes_in_NPT']=='1' for r in ledger if r['reference'] in ('8.12','8.15 中','8.15 下'))
    mixed=check(''.join(chr(0xf0000+i) for i in (2793,742,2792)))
    assert [(x[1],x[2],x[4]) for x in mixed]==[(311,311*i,311*i+334) for i in range(3)]
    print('93 forms in 171 locations, full transition charts and mixed phonation join OK')
    with (OUT/'scope.tsv').open(encoding='utf-8-sig') as fp:
        audited=list(csv.DictReader(fp,delimiter='\t'))
    assert len(audited)==799 and sum(int(r['occurrences']) for r in audited)==243604
    batch=[r for r in audited if r['decision']=='add']
    assert len(batch)==365 and sum(int(r['occurrences']) for r in batch)==43053
    glyph_ids=set()
    letters={}
    for r in batch:
        code=int(r['shape_code'][2:],16)
        assert code<0xf0000 or code==0xf0000+int(r['shape_id'])
        (gid,advance,x0,y0,x1,y1),=check(chr(code))
        assert advance==int(r['width']) and x1>x0 and y1>y0,(r,gid,advance)
        assert float(r['dice_500'])>=.94
        glyph_ids.add(gid)
        if r['feature']=='ss04=1':
            assert r['input_letter']
            letters[r['input_letter']]=chr(code)
    assert glyph_ids==set(range(2575,2940))
    alphabet='abcdefghijklmnopqrstuvwxyz'
    assert set(letters)==set(alphabet)
    assert check(alphabet,'ss04=1')==check(''.join(letters[c] for c in alphabet))
    assert not glyph_ids.intersection(g[0] for g in check(alphabet))
    for c in alphabet:
        assert check(c,'ss04=1')==check(letters[c])!=check(c)
    for c in 'íéèáïàäÉ':
        assert check(c)==check(unicodedata.normalize('NFD',c)),c
    for c,word in zip('ﬁﬂﬀﬃﬄ',['fi','fl','ff','ffi','ffl']):
        assert len(check(c))==1 and len(check(word))==len(word)
        assert check(word,'ss04=1')==check(''.join(letters[ch] for ch in word))
    assert check('é')!=check('Ch','dlig=1')
    with (OUT/'contrasts-740.tsv').open(encoding='utf-8-sig') as fp:
        comparisons=list(csv.DictReader(fp,delimiter='\t'))
    assert len(comparisons)==18 and len({r['example_id'] for r in comparisons})==17
    assert sum(bool(r['feature']) for r in comparisons)==8
    for r in comparisons:
        left=chr(int(r['phonetic_display_code'][2:],16))
        right=chr(int(r['display_code'][2:],16))
        ch=r['letter']
        assert check(ch,*r['feature'].split())==check(right)!=check(left),r
        if r['feature']:
            assert r['feature']=='ss05=1' and check(ch)!=check(right)
        else:
            assert ch==right
    assert check('β')!=check('β','ss05=1')
    assert check('ABCxyz','ss05=1')==check('ABCxyz')
    assert all(r['input_codes'] for r in ledger)
    with (OUT/'input-review.tsv').open(encoding='utf-8-sig') as fp:
        examples={int(r['reading_id']):r for r in csv.DictReader(fp,delimiter='\t')}
    assert len(examples)==244
    by_id={int(r['id']):r for r in ledger}
    with (OUT/'appendix.tsv').open(encoding='utf-8-sig') as fp:
        appendix=list(csv.DictReader(fp,delimiter='\t'))
    assert len(appendix)==891
    for entry in appendix:
        original=by_id[int(entry['reading_id'])]
        assert all(entry[k]==original[k] for k in entry if k!='reading_id')
    for rid,r in examples.items():
        text,style,direct=r['input_text'],r['features'],r['word_text']
        for value,field in [(text,'input_codes'),(direct,'word_codes')]:
            assert ' '.join('U+%04X'%ord(c) for c in value)==r[field]
        assert by_id[rid]['input_codes']==r['input_codes'] and by_id[rid]['features']==style
        result=check(text,*style.split())
        assert result==check(direct)==check(direct,'liga=0'),(rid,text,result,check(direct))
        assert len(result)==len(direct)
        if style:
            assert check(text)!=result
            assert check(unicodedata.normalize('NFC',text),style)==result
        if r['mode']=='元音叠印':
            assert len(result)==1 and 2940<=result[0][0]<2980
            assert (text[1]=='\u0308')==(rid in (6838,6898,6922))
    for k,v in [('ss06=1',50),('ss07=1',43),('ss08=1',6)]:
        assert sum(r['features']==k for r in examples.values())==v
    assert [examples[i]['word_text'].count('-') for i in (2841,2842,2910,3038)]==[1,0,3,1]
    assert examples[2961]['input_text']=='ɾrː' and examples[2962]['input_text']=='rːɾ'
    assert examples[7201]['input_text']=='pₐ' and examples[7203]['input_text']=='pₗ'
    assert [g[1] for g in check('ːː')]==[246,180]
    assert [g[1] for g in check('ːː','kern=0')]==[180,180]
    assert check('aːi')==check('aːi','kern=0')
    assert check('pₐ')[1][5]<100 and check('pₗ')[1][3]<-260
    assert check('pa pl VCa')==check('pa pl VCa','ss06=1')
    assert check('VCa','ss08=1')!=check('VCa')
    print('244 editable examples, no-feature equivalents, NFC and controlled variants OK')
    assert len(ledger)==8294 and all(r['shapes_in_NPT']=='1' for r in ledger)
    for s in (815,816,817,819):
        assert check(chr(0xf0000+s))[0][1]=={815:220,816:220,817:282,819:280}[s]
    cells44=[717,725,726,718,719,724,741,742,743,744,734,735,736,737]
    run44=check(''.join(chr(0xf0000+s) for s in cells44))
    assert len(set(g[0] for g in run44))==14
    assert all(a==311 and l==311*i and r==l+334 for i,(_,a,l,_,r,_) in enumerate(run44))
    with (OUT/'romance-parts.tsv').open(encoding='utf-8-sig') as fp:
        paints=list(csv.DictReader(fp,delimiter='\t'))
    assert len(paints)==len({(r['page'],r['seq']) for r in paints})==1468
    assert len({r['entry_id'] for r in paints})==181
    codes={int(r['display_code'][2:],16) for r in paints}
    assert all(check(chr(c)) for c in codes)
    print('365 additions, ss04, ss05, 18 alphabet comparisons, 8 accents, 5 ligatures, 14 cells and both comparison tables OK')
    # Discretionary Ch must preserve plain text and use exactly the outline
    # displayed by the direct visual address when enabled.
    assert check('Ch','dlig=1')==check(chr(0xf0000+333))
    assert check('–')[0][1:]==(515,0,181,500,229)
    assert check('–')!=check('-')
    with (OUT/'chapter-refs.tsv').open(encoding='utf-8-sig') as fp:
        chapters=list(csv.DictReader(fp,delimiter='\t'))
    assert len(chapters)==90
    for ref in chapters:
        text=ref['printed_reference']
        assert text.startswith('Ch ') and ref['features']=='dlig=1'
        assert len(check(text))==len(text)
        assert check(text,'dlig=1')==check(chr(0xf014d)+text[2:]),ref
    print('90 complete chapter references and en dash OK')
    assert check('y\u0307')==check('\u1e8f')==check(chr(0xf0000+1476))
    below=check('y\u0323')
    assert len(below)==2 and below[1][5]<below[0][3]
    assert check('\u1e8f')[0][5]>check('y')[0][5]
    assert any(row['shape_ids']=='1476' and row['input_codes']=='U+0079 U+0307' for row in ledger)
    groups=[r for r in ledger if r['kind']=='发声图组']
    cells=0
    for r in groups:
        sequence=''.join(chr(int(c[2:],16)) for c in r['input_codes'].split())
        shaped=check(sequence)
        cells+=len(shaped)
        assert len(shaped)==len(sequence)
        for i,(gid,advance,x0,y0,x1,y1) in enumerate(shaped):
            assert advance==311 and x0==311*i and x1==311*i+334,(r,shaped)
    assert (len(groups),cells)==(66,340)
    print('50 additional shapes, Ch ligature and 340 joined phonation cells OK')
    seen=set()
    for row in ledger:
        if not row['input_codes']:continue
        s=''.join(chr(int(v[2:],16)) for v in row['input_codes'].split())
        if unicodedata.combining(s[0]):s='o'+s
        features=tuple(row['features'].split())
        if (s,features) in seen:continue
        glyphs=check(s,*features)
        if 'liga=0' in features:assert len(glyphs)==3,(s,glyphs)
        if set(features) & {'ss02=1','ss03=1','ss04=1','ss05=1'}:
            assert len(glyphs)==1 and glyphs==check(chr(int(row['shape_codes'][2:],16))),(s,glyphs,row)
            assert glyphs!=check(s),(s,'unexpected default substitution')
        seen.add((s,features))
    if any('ss02=1' in feat for text,feat in seen):
        assert sum('ss02=1' in feat for text,feat in seen)==46
    assert sum('ss03=1' in feat for text,feat in seen)==15
    basic='pbt̪d̪tdʈɖcɟkɡqɢʔ'
    assert check(basic)==check(basic,'ss03=1')
    print(len(seen),'unique inputs and feature settings')
    check_print(check)
    for row in chart['entries']:
        assert len(check(row['target']))==1
    for t in ['p͡f','ɡ͡ɣ','ɡ͡ʁ','t͡ʃ']:
        assert len(check(t,'liga=0'))==3
    print(path.name,'HarfBuzz OK')


def proof_wps():
    """Each WPS alias must shape to the same glyph, advance and ink bounds."""
    import csv
    path=OUT/'work'/'SimonCani-NPT-WPS.otf'
    data=path.read_bytes()
    bl=blob(data,len(data),0,None,None)
    fc=face(bl,0)
    f=font(fc)
    configure(f)
    with (path.parent/'wps-codes.tsv').open(encoding='utf-8-sig',newline='') as fp:
        rows=list(csv.DictReader(fp,delimiter='\t'))
    assert len(rows)==len({r['WPS'] for r in rows})==len({r['NPT'] for r in rows})==3153
    for row in rows:
        a,b=[run(f,chr(int(row[k][2:],16))) for k in ('NPT','WPS')]
        assert a==b and len(a)==1 and a[0][0],(row,a,b)
    print(len(rows),'WPS alias comparisons OK')
    proof(path)


if __name__=='__main__':
    if '--wps' in sys.argv:
        proof_wps()
    else:
        for file in [OUT/'SimonCani-NPT.otf',OUT/'work'/'SimonCani-Study.otf']:
            if file.exists():proof(file)

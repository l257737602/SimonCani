"""Location-specific readings. MAIN page numbers are 1-based, seq is paint order.
All assertions refer to the PDF checksums in Plan. No lookup by extracted text.
"""
import csv, sqlite3
from collections import Counter
from phones import verify_phones
from nasals import verify_nasals
from stops import verify_stops
from signs import verify_signs
from phonics import verify_phonics
from finished import OFFIPA, verify_finished
from scope_parts import SLICES as SCOPE, ITALIC
ITALIC_LETTER={s:c for c,s in ITALIC.items()}
from appendix import verify_appendix
from input_plan import SELECTED,decide
from details import verify_details
from vowels import verify_vowels,POTENTIAL
from fontTools.ttLib import TTFont
from plan import OUT, WORK, Plan, IPA_TEXT, u

NOTES={
  477:'§9.30 同一页有两种读法。序号 1379 是官方 IPA 对照，2037 是作者的龈后颤音。',
  658:'§9.31 官方 IPA 对照作软腭边音，作者改作小舌边音。另见 #1001。',
  598:'图 9.2.3 齿龈闪音 flap。对照 #597 轻击音及 #456 颤音。',
  2107:'§9.22 强齿龈颤音。竖线表示力度，和时长符号分开。',
  780:'图 7.1 双唇擦音。图 7.3 上半与图 7.4 列在近音行。',
  828:'图 7.1 向上箭头旁印 Downstep。§7.28 作 upstep，U+A71B。',
  829:'图 7.1 向下箭头旁印 Upstep。§7.28 作 downstep，U+A71C。',
  873:'图 7.1 序号 836 对应穿过字身的波浪号，1068 对应上方鼻化号。详见 readings.tsv。',
  918:'图 7.1 标 Low falling。§7.28 同形标 low rising，附标为 U+1DC5。',
  919:'图 7.1 升降调栏的印形可用 o + U+1DC9。§7.28 把这一印形列为额外组合，升降调另见 #1129。',
  985:'§7.28 半高调。兼容输入 U+E8FA，保留 U+F03D9。',
  1043:'图 7.2 上表 B5，与图 8.3 的 #1440 字宽不同。',
  1122:'§7.28 半低调 U+E8FB，与 #985 成对。',
  1129:'§7.28 的 rising-falling，o + U+1DC8。对照图 7.1 的 #919。',
  1131:'§7.28 额外组合，形如 o + U+1DC6。',
  1476:'§8.11 格内中央。y 使用上点 U+0307，可输入 ẏ。e、a、i 使用下点。',
  1132:'§7.28 额外组合，形如 o + U+1DC7。'}
def codes(text):
    return ' '.join(u(ord(c)) for c in text)
def pack(xs):
    return ' '.join(map(str,xs))

def printed_page(page):
    # The new chapter starts a different pagination sequence. Deliberately
    # restrict these offsets to the batches already checked.
    if 1<=page<=67:return page+80
    if 68<=page<=145:return page+74
    if 146<=page<=167:return page+50
    if 168<=page<=227:return page-167
    raise ValueError(('unverified printed page',page))

class Ledger:
    def __init__(self,p,db,cm):
        self.p=p
        self.cm=cm
        self.db=db
        self.rows=[]
        self.parts=[]
        self.used=set()
        self.pages={}
        for page in range(1,228):
            self.pages[page]={q:(sid,x,y,e) for q,sid,x,y,e in db.execute(
                'select seq,sid,x,y,em from evidence where doc=1 and page=? and rotated=0 order by seq',(page,))
                if p.shapes[sid]['ops']}
    def area(self,page,left,right,low,high):
        return [(q,sid,x,y,e) for q,(sid,x,y,e) in self.pages[page].items()
                if left<=x<=right and low<=y<=high]
    def add(self,page,where,q,sid,label,text='',kind='IPA',note='',features=''):
        qs=[q] if isinstance(q,int) else list(q)
        ids=[sid] if isinstance(sid,int) else list(sid)
        actual=[self.pages[page][s][0] for s in qs]
        assert actual==ids and len(qs)>0,(where,page,qs,actual,ids)
        num=len(self.rows)+1
        # Resolve each occurrence before the chapter-specific tables are
        # exported. Preserve the original paint order even on a line break.
        if num in SELECTED:
            assert not text and not features
            item=decide(self.p,num,ids,label,note)
            assert item.word and all(ord(c) in self.cm for c in item.word)
            text,features,label,note=item.text,item.feature,item.label,item.note
        assert text and all(ord(c) in self.cm for c in text),(where,text,codes(text))
        for order,(seq,i) in enumerate(zip(qs,ids)):
            assert (page,seq) not in self.used,(page,seq)
            self.used.add((page,seq))
            self.parts.append((1,page,seq,i,num,order))
        display=[self.p.rows[i]['cp'] for i in ids]
        self.rows.append((num,1,page,printed_page(page),where,pack(qs),pack(ids),label,kind,
                          codes(text),features,pack(u(x) or '-' for x in display),
                          int(all(x in self.cm for x in display)),note))
    def tones(self):
        add=self.add
        labels='极高 高 中 低 极低 升 降 高升 低升 升降'.split()
        marks=[0x30b,0x301,0x304,0x300,0x30f,0x30c,0x302,0x1dc4,0x1dc5,0x1dc8]
        for page,ref,vs,bars in [
           (2,'7.1',[1152,1154,1156,1157,1158,1170,1172,1173,1174,1176],
            [1160,1162,1164,1166,1168,1178,1180,1182,1184,1186]),
           (20,'§7.28',[948,983,1016,1050,1089,1214,1269,1329,1367,1412],
            [953,987,1021,1055,1094,1219,1274,1334,1372,1417])]:
            for j,label in enumerate(labels):
                shape=[904,905,906,907,908,915,916,917,918,919 if page==2 else 1129][j]
                issue=page==2 and j>=8
                add(page,ref,vs[j],shape,label+' · 元音',
                    'o'+chr(marks[j]),'分歧' if issue else 'IPA',NOTES.get(shape,''))
                parts=[[909,911,912,913,914,920,921,922,923,924][j],910]
                if j==9:parts.insert(1,925)
                add(page,ref,range(bars[j],bars[j]+len(parts)),parts,label+' · 调符',
                    '˥˦˧˨˩'[j] if j<5 else '', 'IPA' if j<5 else '部件组',
                    '只记录组合轮廓，未指定精确调值序列。' if j>=5 else '横线与竖杆合读。')
                if page==20:
                    add(page,ref,[943,978,1011,1045,1084,1209,1264,1324,1362,1407][j],
                        [1115,1117,1118,1119,1120,1123,1125,1126,1127,1128][j],label+' · 附标',chr(marks[j]))
        for page,ref,seqs in [(2,'7.1',[92,94,171,173]),(20,'§7.28',[1508,1493,1526,1546])]:
            for q,sid,label,t in zip(seqs,[828,829,798,797],['升阶','降阶','整体上升','整体下降'],'ꜛꜜ↗↘'):
                add(page,ref,q,sid,label,t,'分歧' if page==2 and sid in NOTES else 'IPA',NOTES.get(sid,''))
        for q,sid,label,c in [(1148,985,'半高',0xe8fa),(1164,1122,'半低',0xe8fb)]:
            add(20,'§7.28',q,sid,label,chr(c),'项目码',NOTES[sid])
        for j,sid in enumerate([919,*range(1131,1143)]):
            form=['o\u1dc9','o\u1dc6','o\u1dc7'][j] if j<3 else ''
            add(20,'§7.28',2032+2*j,sid,'额外组合 '+str(j+1),form,'仅形似' if form else '仅定位',
                '作者举例说明可构造的其他组合。不能据此推定标准调值。')
    def ipa(self):
        add=self.add
        self.ipa_letters={}
        pulmonary=[
            ('塞音','pbtdʈɖcɟkɡqɢʔ',[280,151,278,128,476,928,667,929,183,276,698,657,480]),
            ('鼻音','mɱnɳɲŋɴ',[279,926,270,927,799,388,659]),
            ('颤音','ʙrʀ',[656,456,614]),('闪音','ⱱɾɽ',[965,597,477]),
            ('擦音','ɸβfvθðszʃʒʂʐçʝxɣχʁħʕhɦ',[780,662,285,152,387,372,133,273,930,759,933,934,347,935,199,936,939,664,940,941,153,437]),
            ('边擦音','ɬɮ',[931,932]),('近音','ʋɹɻjɰ',[937,634,610,364,493]),
            ('边近音','lɭʎʟ',[287,938,652,658])]
        cells=self.area(2,126,530,560,670)
        assert len(cells)==59
        for y,(label,chars,ids) in zip([665,651,636,622,608,594,579,565],pulmonary):
            line=sorted((x,q) for q,s,x,cy,e in cells if abs(y-cy)<3)
            for (x,q),c,s in zip(line,chars,ids,strict=True):
                self.ipa_letters[s]=c
                add(2,'7.1',q,s,'肺气流 · '+label,c,'IPA',NOTES.get(s,''))
        for qs,start,label,letters in [
            ([1758,1766,1781,1796,1813],942,'搭嘴音','ʘǀǃǂǁ'),
            ([1839,1855,1864,1871,1879],947,'内爆音','ɓɗʄɠʛ')]:
            for i,(q,c) in enumerate(zip(qs,letters)):add(2,'7.1',q,start+i,label,c)
        for q in (1896,1907,1924,1932,2187):add(2,'7.1',q,952,'挤喉音附标','ʼ')
        for q,s,c in zip([1962,1987,2014,2042,2067,2086,2120,2150,2287,2304,2308,2310],
                         [953,171,495,954,955,956,768,777,957,958,959,960],[*'ʍwɥʜʢʡɕʑɺɧ','k͡p','t͜s'],strict=True):
            add(2,'7.1',q,s,'其他符号' if s<959 else '连弧示例',c,features='liga=0' if s>=959 else '')
        vowels='iyɨʉɯueøɪʏʊɘɵɤoɛœɜɞʌɔæɐəaɶɑɒ'
        ids=[275,156,547,566,375,127,346,554,274,371,288,344,961,962,351,272,555,368,963,385,281,373,311,269,271,964,310,376]
        self.off_vowels={}
        for q,sid,c in zip([q for q in self.pages[2] if 2435<=q<=2474],ids,vowels,strict=True):
            add(2,'7.1',q,sid,'元音',c)
            self.off_vowels[382 if sid==962 else sid]=c
    def marks(self):
        add=self.add
        labels='清化 浊化 送气 更圆唇 较少圆唇 前移 后移 央化 成节 中央化 非成节 卷舌化 气声 嘎裂声 舌唇音 唇化 腭化 软腭化 咽化 降低 升高 舌根前移 舌根后移 齿音 舌尖音 舌叶音 鼻化 鼻腔除阻 舌边除阻 无可闻除阻'.split()
        ids=[*range(837,849),*range(866,873),874,875,876,877,892,893,894,873,895,896,897]
        chart=[522,529,540,553,566,575,586,598,622,623,624,647,730,744,758,769,782,792,
               808,851,852,853,896,1041,1048,1057,1068,1083,1100,1118]
        prose=[89,158,455,617,693,1131,1170,1292,1571,1319,1611,1880,287,313,1805,2105,2161,
               2307,2447,1266,1245,784,820,2710,2799,2844,2663,3070,None,3153]
        for label,s,q,q2 in zip(labels,ids,chart,prose,strict=True):
            t=chr(self.p.rows[s]['cp'])
            add(2,'7.1',q,s,label,t, note=NOTES.get(s,''))
            if q2:add(19,'§7.26',q2,{844:1097,848:1100}.get(s,s),label,t)
        for page,q,s in [(2,836,873),(19,2386,975),(19,2521,975)]:
            add(page,'7.1' if page==2 else '§7.26',q,s,'软腭化或咽化','\u0334','IPA',NOTES[873])
        for q in (2391,2525):add(19,'§7.26',q,883,'穿过字身的波浪号','t\u0334')
        add(19,'§7.26',3272,1111,'可闻除阻','\u0359','形似候选','canIPA 下置星号，仅作排印候选。')
        forms={s:t for s,t in IPA_TEXT.items() if 849<=s<=903}
        forms.update({746:'d̥',616:'n̩',379:'ɹ̩',715:'a̤',549:'ẽ',552:'õ',481:'ɫ',860:'ë',861:'ö'})
        for q,(s,x,y,e) in self.pages[2].items():
            if 648<=q<=1141 and s in forms:add(2,'7.1',q,s,'附标示例',forms[s])
        for q,q2,s,s2,label,t in [
            (276,47,268,268,'主重音','ˈ'),(294,79,461,461,'次重音','ˌ'),(299,96,282,282,'长','ː'),
            (323,120,341,341,'半长','ˑ'),(337,152,830,830,'超短','\u0306'),(359,618,832,1114,'小组界','|'),
            (383,[650,651],833,[1114,1114],'大组界','‖'),(436,686,834,834,'连读','‿')]:
            add(2,'7.1',q,s,label,t)
            add(20,'§7.27',q2,s2,label,t)
        add(2,'7.1',400,90,'音节界','.')

        for q,s,t in [(660,278,'tʰ'),(663,128,'dʰ'),(710,269,'ə˞'),(714,310,'ɑ˞'),(915,278,'tʷ'),(919,128,'dʷ'),
                      (922,278,'tʲ'),(927,128,'dʲ'),(929,278,'tˠ'),(934,128,'dˠ'),(937,278,'tˤ'),(942,128,'dˤ'),
                      (1143,128,'dⁿ'),(1146,128,'dˡ'),(1149,128,'d̚')]:
            last={'ʰ':839,'˞':848,'ʷ':869,'ʲ':870,'ˠ':871,'ˤ':872,'ⁿ':895,'ˡ':896,'̚':897}[t[1]]
            add(2,'7.1',[q,q+1],[s,last],'附标示例',t)
    def vowels(self):
        blank=POTENTIAL
        expected={slot:sid for sid,(cp,slot) in self.p.vowels.items()}
        targets={slot:chr(c) for c,slot in self.p.vowels.values()}
        off={self.p.vowels[s][1]:c for s,c in self.off_vowels.items()}
        for page,ref,heights,slots in [
            (13,'7.2 canIPA',[510,495,478,462,445,430],set(expected)-blank),
            (13,'7.2 offIPA',[392,377,360,343,327,312],set(off)),
            (35,'8.3',[332,315,298,281,264,248],set(expected))]:
            found=set()
            for q,s,x,y,e in self.area(page,60 if page==35 else 120,270 if page==35 else 452,min(heights)-3,max(heights)+3):
                if page==13 and 245<x<341:continue
                row=min(range(6),key=lambda i:abs(y-heights[i]))
                assert abs(y-heights[row])<3,(s,y)
                right=x>(165 if page==35 else 300)
                base=(178 if right else 69) if page==35 else (350 if right else 137)
                col=round((x-base-row*1.1)/19.6)+5*right
                slot=chr(65+row)+str(col)
                assert slot not in found and slot in slots,(q,x,y,slot)
                found.add(slot)
                sid=1043 if page==13 and slot=='B5' else expected[slot]
                if ref.endswith('offIPA'):
                    label='对照';text=off[slot];kind='IPA'
                else:
                    label='潜在' if slot in blank else '实列'
                    text=targets[slot];kind='项目码'
                self.add(page,ref,q,sid,f'{slot} · {label}',text,kind,NOTES.get(sid,''))
            assert found==slots,(ref,found^slots)
    def consonants(self):
        places='双唇 唇齿 齿 齿龈 龈后 龈后舌背 硬腭 软腭 小舌 咽 喉'.split()
        # Pair the voicing rows in 7.4 with their combined rows in 7.3.
        # The glottal stop spans two baselines. Keep its own label.
        grid=[
          (508,0,'鼻音 +','279 926 270 270 927 1054 799 388 659'),
          (494,1,'塞音 −','280 278 345 476 667 183 698'),(485,1,'塞音','480'),
          (480,1,'塞音 +','151 128 629 928 670 276 657'),
          (463,2,'缝形塞擦音 −','1053 1052'),(450,2,'缝形塞擦音 +','692'),
          (434,3,'沟形塞擦音 −','352 459'),(421,3,'沟形塞擦音 +','353 277'),
          (405,4,'缝形擦音 −','285 387 347 199 939 940'),(392,4,'缝形擦音 +','152 372 492 653 664'),
          (376,5,'沟形擦音 −','133 804 933 356'),(363,5,'沟形擦音 +','273 989 934 759'),
          (347,6,'近音 −','780 1047 1048 1050 1073 153'),(334,6,'近音 +','662 937 786 668 364 493 665 955 437'),
          (317,7,'圆唇近音 −','1049 1002'),(305,7,'圆唇近音 +','610 634 495 171'),
          (288,8,'颤音 +','656 456 614'),(275,9,'闪音 +','597 1051'),
          (260,10,'边音 +','287 287 938 1003 652 1001'),(245,11,'边擦音 −','931'),(230,11,'边擦音 +','1000')]
        small=[605,583,562,541,520,499,477,457,435,415,393,371]
        def col(x,e,sid,left,step):
            return round((x+e*self.p.shapes[sid]['width']/2000-left)/step)
        cells=self.area(16,164,330,225,515)
        key={}
        def record(page,q,s,place,desc):
            paren=place==2 and s in (270,287) or (page==14 and s==634)
            note=NOTES.get(s,'')
            if s==1073:note='图 7.3 上半未列。'
            if paren:note+='原图加括号。'
            self.add(page,'7.4' if page==16 else '7.3 canIPA',q,s,places[place]+' · '+desc,
                     chr(self.p.rows[s]['cp']),'原形码',note)
        for y,row,desc,ids in grid:
            items=sorted((x,q,s,e) for q,s,x,cy,e in cells if abs(y-cy)<2.5 and s not in (147,149))
            assert [s for x,q,s,e in items]==list(map(int,ids.split())),(y,items)
            for x,q,s,e in items:
                place=col(x,e,s,175.7,14.62)
                assert (row,place,s) not in key
                key[row,place,s]=desc
                record(16,q,s,place,desc)
        assert len(key)==84
        for q,s,x,y,e in self.area(14,150,527,365,611):
            if s in (147,149):continue
            place=col(x,e,s,168,34.3)
            row=min(range(12),key=lambda i:abs(y-small[i]))
            assert abs(y-small[row])<3
            record(14,q,s,place,key.pop((row,place,s)))
        assert list(key)==[(6,8,1073)]
        # In the lower comparison panel, italics and ellipses are meaningful.
        # Preserve the original glyph variants. An arc may be drawn much later.
        lower=[305,285,262,241,220,199,178,157,134,116,93,72]
        rows='鼻音 塞音 塞擦音 沟形塞擦音 擦音 沟形擦音 近音 唇化近音 颤音 闪音 边音 边擦音'.split()
        groups={934:([934,935,983],[204,247,458],'p͡f'),936:([936,937,984],[213,214,969],'t͜s'),
                938:([938,939,985],[99,232,969],'d͜z'),940:([940,941,982],[213,1063,458],'t͡ʃ'),
                942:([942,943,981],[99,651,458],'d͡ʒ'),973:([973,974,975],[212,144,801],''),
                875:([875,876,877],[231,144,803],'')}
        tails={q for qs,_,_ in groups.values() for q in qs[1:]}
        for q,s,x,y,e in self.area(14,150,530,62,312):
            if s in (147,149) or q in tails:continue
            place=col(x,e,s,168,34.3);row=min(range(12),key=lambda i:abs(y-lower[i]))
            assert abs(y-lower[row])<3
            qs,ss,t=groups.get(q,([q],[s],''))
            note='下表对照写法，保留斜体、括号与省略符的原页证据。'
            if t:note='保留连弧，不自动合成单字形。'
            tied=bool(t)
            if not tied and len(ss)==1 and s in self.ipa_letters:
                t=self.ipa_letters[s]
                note='本格与图 7.1 同形。格位遵从图 7.3 下半，括号见原页。'
            kind='连弧' if tied else 'IPA' if t else '省略' if s==263 else '仅定位'
            if s in OFFIPA:
                assert not t and ss==[s]
                t=chr(self.p.rows[s]['cp'])
                kind='原形码'
                note='图 7.3 下表的对照印形，保留原图写法。此处的格位不代表通用 IPA 映射。'
            features='liga=0' if tied else ''
            if not t and s in SCOPE:
                if len(ss)==1 and s in ITALIC_LETTER:
                    t=ITALIC_LETTER[s]
                    features='ss04=1'
                    kind='斜体字母'
                    note='原图中的斜体小写字母。只在本格启用 ss04，不据字母推定音值。'
                else:
                    assert all(k in SCOPE for k in ss)
                    t=''.join(chr(self.p.rows[k]['cp']) for k in ss)
                    kind='原形码'
                    note='保留本格的斜体写法和并列顺序。原形码只用于核对字样。'
            self.add(14,'7.3 offIPA',qs,ss,places[place]+' · '+rows[row],t,kind,note,features)
    def contrasts(self):
        for j,(a,b,x,y,chars) in enumerate([
            (1999,2002,653,382,'ɣɤ'),(2007,2010,387,961,'θɵ'),(2015,2018,269,344,'əɘ'),
            (2023,2026,288,937,'ʊʋ'),(2031,2034,481,931,'ɫɬ'),(2039,2041,199,939,'xχ'),
            (2046,2049,799,388,'ɲŋ'),(2054,2057,388,927,'ŋɳ')]):
            for q,s,c in [(a,x,chars[0]),(b,y,chars[1])]:
                self.add(27,'§7.38',q,s,'辨形组 '+str(j+1),c,'对照','保留区别。')
        for q,q2,s,word in [(68,72,160,'fi'),(77,80,209,'fl'),(85,89,162,'ff'),(94,99,177,'ffi'),(104,109,1394,'ffl')]:
            self.add(28,'§7.39',range(q,q+len(word)),[{'f':285,'i':275,'l':287}[c] for c in word],word+' · 分写',word,'对照')
            self.add(28,'§7.39',q2,s,word+' · 连字',chr(self.p.rows[s]['cp']),'排印例','此处专用兼容字符展示原书的连写反例。通常输入分开的字母。')
        for i,(s,t,base,pair) in enumerate(zip([352,353,459,277],'ʦʣʧʤ',[[278,133],[128,273],[278,356],[128,759]],['ts','dz','tʃ','dʒ'])):
            self.add(30,'§7.45',604+3*i,s,'单符号',t,'对照')
            self.add(30,'§7.45',range(679+i*5,682+i*5),[base[0],315,base[1]],'加号分写','+'.join(pair),'对照')
            self.add(30,'§7.45',range(749+i*4,751+i*4),base,'相邻两字母',pair,'对照')
    def build(self):
        self.ipa()
        self.marks()
        self.tones()
        self.vowels()
        self.consonants()
        self.contrasts()
        verify_vowels(self)
        verify_phones(self)
        verify_nasals(self)
        verify_stops(self)
        verify_details(self)
        verify_appendix(self)
        verify_signs(self)
        verify_phonics(self)
        verify_finished(self)
        # Add at the end so the original ledger IDs remain stable. The
        # feature applies only to the right example, never to a whole pair.
        from contrast_draw import PAIRS,RIGHT,ALTERNATES
        for i,(q1,s1,q2,s2) in enumerate(PAIRS,1):
            name=f'第 {i} 组 · '
            self.add(28,'§7.40',q1,s1,name+'左侧音标',chr(self.p.rows[s1]['cp']),'原形码',
                     '这是原书用于辨形的音标，保留左侧字样。')
            script='希腊字母' if i<=12 else '西里尔字母'
            self.add(28,'§7.40',q2,s2,name+'右侧'+script,RIGHT[s2],'字母对照',
                     '此处按右侧文字的字母输入，不能据此替换左侧音标。','ss05=1' if s2 in ALTERNATES else '')

FIELDS='id doc page printed_page reference paint_seq shape_ids label kind input_codes features shape_codes shapes_in_NPT note'.split()
def export_readings(p,db,cm):
    book=Ledger(p,db,cm)
    book.build()
    assert SELECTED.issubset(r[0] for r in book.rows)
    with db:
        db.execute('drop table if exists reading_parts')
        db.execute('drop table if exists readings')
        db.execute('create table readings(id integer primary key, doc int, page int, printed_page int, '+
                   ','.join(f+' text' for f in FIELDS[4:-2])+',shapes_in_NPT int,note text)')
        db.execute('''create table reading_parts(doc int,page int,seq int,sid int,reading_id int references readings(id),
                      part int,primary key(doc,page,seq),unique(reading_id,part))''')
        db.executemany('insert into readings values('+','.join('?' for k in FIELDS)+')',book.rows)
        db.executemany('insert into reading_parts values(?,?,?,?,?,?)',book.parts)
        total=db.execute('select count(*) from reading_parts join evidence using(doc,page,seq,sid)').fetchone()[0]
        assert total==len(book.parts)
    with (OUT/'readings.tsv').open('w',encoding='utf-8-sig',newline='') as fp:
        writer=csv.writer(fp,delimiter='\t',lineterminator='\n')
        writer.writerow(FIELDS)
        writer.writerows(sorted(book.rows,key=lambda r:(r[2],int(r[5].split()[0]))))
    print('Readings',len(book.rows),'parts',total,Counter(r[4] for r in book.rows))

if __name__=='__main__':
    with sqlite3.connect(WORK/'pages.sqlite') as db:
        export_readings(Plan(),db,TTFont(OUT/'SimonCani-NPT.otf').getBestCmap())

"""Chinese first drafts by printed object in E02a. Ranges are half-open Unicode scalar offsets.
Indices here are only for editing this fixed edition. Public keys are source bookmarks + paint numbers.
"""
import re
from hashlib import sha256

def translations(figs, objects, aligned, cells, voices):
    assert sha256('|'.join(f['id'] for f in figs).encode()).hexdigest()=='cf9f976431564272d742f9535a1b285fe0be3a31d6e328511878202db53674d4'
    edits={}
    def raw(i,k):return objects[i][k].text
    def put(i,k,v,lo=0,hi=None,reason='图内标注',width=None):
        hi=len(raw(i,k)) if hi is None else hi
        assert 0<=lo<hi<=len(raw(i,k)) and (i,k) not in edits,(i,k,lo,hi)
        edits[i,k]=(lo,hi,v,reason,width)
    def many(i,ids,words):
        vs=words.split('|')
        if isinstance(ids,int):ids=range(ids,ids+len(vs))
        assert len(ids)==len(vs),(i,ids,vs)
        for k,v in zip(ids,vs):put(i,k,v)
    def prefix(i,k,z,until):
        put(i,k,z,0,raw(i,k).index(until))
    def tr(mark):return aligned[mark]['中文译文'].strip()
    def origin(mark):return '分章译文 '+aligned[mark]['段落']
    for i in (0,1):
        many(i,[0,2,4,6,8,10,11],'重读或非重读|重读|非重读|非重读|重读或非重读|不圆唇|圆唇')
    many(0,[12,14],'半圆唇|，或重合')
    many(2,[0,2,4,6,7,9,10],'宽|窄|同音色|宽，第二成分|圆唇|窄，第二成分|圆唇')
    many(3,[0,1,3,4,6,8,9,10,12,13,14],
         '单元音（短或长）|与宽双元音|单元音（短或长）|与窄双元音|单元音（短或长）与同音色双元音|单元音（短或长）|与第二成分圆唇的|宽双元音|单元音（短或长）|与第二成分圆唇的|窄双元音')
    many(4,0,'闭口|开口|央向')
    many(6,2,'缝隙型|有沟型')
    many(7,0,'颤音|轻击音|闪音')
    prefix(10,1,'汉语第四声',':')
    # In 2.11 only change the legend. Preserve the high dots and every printed symbol in the examples.
    for k,m in enumerate(figs[11]['marks']):
        put(11,k,tr(m).split('　')[0],0,raw(11,k).index(':')+1,origin(m))
    put(12,0,'V 软腭，U 悬雍垂，P 咽，F 咽峡弓，T 舌')
    many(13,[1,3,5,7,9,10,12,14,16,18,20,22,24,25,27,28,30,32,34,36,38,64,65],
         '下唇|上唇|上齿|齿龈|龈后|3–4　前腭|硬腭|前软腭|软腭|悬雍垂|咽|舌尖|舌叶|10–1　舌冠|舌背（前、中、后部）|12+　舌根|声门（通入喉部）|1 ＝ 声襞（声带）|3 ＝ 杓状软骨|会厌（盖住气管）|鼻腔|（对应 C 中的 e，其中|a 唇部，b 口腔，c 咽部，d 喉部）')
    many(14,0,'胸廓|膈|肌|腹|部|静息时的|膈肌位置|充分|吸气|膈式|呼气|吸气|不足')
    many(15,[0,3,9,14,15,16,17,19,21,24,26,28,30,33,50],
         'E. 弱清声|F. 弱浊声|F+. 弱式混合发声|耳语|气声|耳语声|A. 呼吸|B. 闭塞|C. 清声|D. 浊声|H. 嘎裂声|I. 假声|J. 紧声|K. 粗声|G. 混合发声')
    many(21,[36,40,58,76],'图式|符号|实际|通行')
    many(22,[0,5,10,12,13,18,23,26,27],'鼻音|塞音|塞狭音|狭音|有沟狭音|近音|颤音|边音|（括号内的符号和单列的符号表示浊音，h 除外）')
    many(22,[30,31,32,33,34,37,38,39,40,41],'双唇|唇齿|齿|齿龈|龈后|硬腭|软腭|软腭圆唇|小舌|喉')
    many(39,[0,5,10,15],'完结|悬置|疑问|接续')
    many(40,[0,2],'疑问|正常')
    # The height of the letters in 6.21 and 13.2.1 is data. Their four translations go below each diagram.
    many(42,[0,1,2,5,6,7,8,9,10,11,12,13], '声调和词调|平调|或|超高|高|中|低|超低|相对降阶|相对升阶|曲折调|或')
    many(42,16,'升调|降调|高升调|低降调|升降调|整体上升|整体下降|超音段标记|主重音')
    many(42,[26,28,32,35,38,39,40,43,44,45,47,50,51,53,55],
         '次重音|长|半长|超短|小|（音步）|群|大|（语调）|群|音节分界|连读|（没有|停顿）|附加符号')
    put(42,56,'（主符号带下伸部时，附加符号可以写在上方，如',hi=len(raw(42,56).rstrip())-1)
    many(42,[59,61,63,65,67,69,71,73,75,76,80,81],'清化|浊化|送气|更圆唇|圆唇程度减弱|前移|后移|央化|向正中部央化|成音节|非成音节|儿化')
    many(42,[95,97,99,101,103,105,107,109,111,112,116,117,132,138],
         '气声|嘎裂声|舌唇|唇化|硬腭化|软腭化|咽化|软腭化或咽化|抬高|降低|舌根前伸|舌根后缩|＝清软腭近音）|＝浊唇软腭擦音）')
    many(42,[141,143,145,147,149,151,153],'齿|舌尖|舌叶|鼻化|鼻腔除阻|边音除阻|除阻无声')
    many(42,224,'双唇|爆破音|辅音（肺气流）|辅音（非肺气流）|其他符号|鼻音|颤音|轻击音或闪音|擦音|擦边音|近音|边近音|同一格内符号成对时，右边的表示浊音。灰底表示编表者认为不可能的构音。|唇齿|齿|齿龈|龈后|卷舌|硬腭|软腭|小舌|咽|声门|国际音标')
    many(42,[249,250,251,253,255,257,259,261,262,264,266,268,270,272,273,275,277,279],
         '（官方版，1993 年，1996 年修订，2005 年更新）|双唇|吸着音|齿|齿龈（后）|腭龈|齿龈边|双唇|浊内爆音|齿／齿龈|硬腭|软腭|小舌|例如|挤喉音|双唇|齿／齿龈|软腭')
    many(42,[281,283,285,287,289,291,293,295,297,298,300,301,302,305,306],
         '清唇软腭擦音|浊唇软腭近音|浊唇硬腭近音|清会厌擦音|浊会厌擦音|会厌爆破音|清龈腭擦音|浊龈腭擦音|齿龈边闪音|齿龈擦音|塞擦音和双重构音|必要时可用连结弧|连接两个符号表示。|和|同时发')
    many(42,315,'元音|前|央|后|闭|半闭|半开|开|两个符号并列时，右边的|符号（以及')
    put(42,303,'',reason='原行末点号并入中文句末')
    put(42,326,'）表示圆唇。')
    heights='高 (A)|次高 (B)|半高 (C)|半低 (D)|次低 (E)|低 (F)'
    cols='前|前央|央|后央|后'
    rounded='前圆唇|前央圆唇|央圆唇|后央圆唇|后圆唇'
    for k in (0,77):many(43,k,heights)
    many(43,6,rounded)
    many(43,41,cols)
    many(44,[43,46,49,52,55,58,61,64,67,70,73,76],'鼻音|塞音|塞狭音|有沟塞狭音|狭音|有沟狭音|近音|圆唇近音|颤音|轻击音和闪音|边音|狭边音')
    many(44,[255,258,261,264,267,270,273,276,279,282,284,287],'鼻音|塞音|塞擦音|有沟塞擦音|擦音|有沟擦音|近音|唇化近音|颤音|轻击音和闪音|边音|擦边音')
    many(45,0,'鼻音|塞音|狭音|近音|颤音|圆唇|轻击音／闪音|缝隙型|有沟型|双唇|唇齿|齿|齿龈|（舌尖）龈后|“龈后舌背”|硬腭|咽|声门／喉|清浊|软腭|小舌|边音|塞狭音|缝隙型|有沟型|狭音')
    for i,off in ((50,0),(72,2),(150,2)):
        if off:many(i,0,'不圆唇|圆唇')
        many(i,off,'高 (A)|闭|中|开|次高 (B)|半高 (C)|半低 (D)|次低 (E)|低 (F)|'+cols+'|'+rounded)
    many(56,[0,2],'圆唇|不圆唇')
    many(58,0,'展唇|中性|（或正常）|垂直|圆唇|半|圆唇|圆唇')
    for i in (57,60,176):
        pos={int(t.get('data-s'))+len(t.text)-1:j for j,t in enumerate(objects[i])}
        for m in figs[i]['marks']:
            end=int(cells[m]['last_seq'])
            k=pos[end]
            text=tr(m)
            if not re.search('[一-龥]',text):continue
            start=0
            if i==57 and k not in (0,80):
                text=text.split('　')[-1]
                old=raw(i,k)
                start=old.rfind(']')+1 if ']' in old else old.rfind(')')+1
                while start<len(old) and old[start]==' ':start+=1
            put(i,k,text,start,reason=origin(m))
    for k,t in enumerate(objects[62]):
        if m:=re.search(r'o[r\U000f007c] ',t.text):
            put(62,k,'或',m.start(),m.end())
    many(74,0,'英国英语若干单元音|在男声、女声、童声之间的差异|（含非重读的 /i, u/）。|意大利语七个重读单元音|在男声、女声、童声|之间的差异。')
    many(74,46,'女声|男声|童声')
    many(76,0,'边音（近音）|单侧边音（近音）|单侧狭边音|舌面平展|舌面成沟')


    # Each narrow column is a single Chinese name. Preserve a source entry for
    # every separate paint run, including the short r. outside the old ranges.
    def join_header(i,first,rest,name):
        ref='t'+objects[i][first].get('data-s')
        for k in (first,*rest):
            edits[i,k]=(0,len(raw(i,k)),name if k==first else '',
                        ('完整列名 ' if k==first else '同列并入 ')+ref,None)

    join_header(22,35,[36],'前突唇龈后硬腭')
    # The official and canIPA tables in 7.3 use different column orders.
    for offset,labels in [
        (0,[(0,'双唇'),(2,'唇齿'),(4,'齿'),(6,'齿龈'),(8,'卷舌'),(10,'硬腭'),(12,'软腭'),
            (13,'小舌'),(15,'咽'),(17,'声门'),(19,'龈后')]),
        (21,[(0,'双唇'),(2,'唇齿'),(4,'齿'),(6,'齿龈'),(8,'龈后'),(10,'硬腭'),(12,'软腭'),
             (13,'小舌'),(15,'咽'),(17,'喉'),(19,'龈后舌背')])]:
        for j,(start,title) in enumerate(labels):
            stop=labels[j+1][0] if j<len(labels)-1 else (21 if offset==0 else 22)
            join_header(44,offset+start,range(offset+start+1,offset+stop),title)

    for i in [80,81,82]:put(i,26,'清浊')
    many(80,[44,67,87,89,94,96,117,128,130,134,138,140,152,153,155,157,159,161,162],
         '双唇|双唇圆唇|硬腭化双唇|小舌化双唇|唇舌尖|唇齿|唇齿圆唇|硬腭化唇齿|小舌化唇齿|齿–双唇|前齿|齿前|齿|唇齿化齿|齿圆唇|小舌化齿|齿龈交界|齿龈|辅音音素（1）')
    many(80,[167,169,171,175,181,185,187,189],'塞音|有沟狭音|近音|狭颤音|狭边音|狭音|有沟塞狭音|塞狭音')
    for k,name in zip((163,164,173,174,177,178,179,180,183,184),'鼻音 半鼻音 边化近音 颤音 闪音 轻击音 边化轻击音 边近音 单侧边近音 半边音'.split()):
        put(80,k,name,hi=raw(80,k).rindex('('))
    many(81,[56,58,93,94,107,110,122,128,157,166,167,177,182,193,201,202,235,236,240,244,248,250,256,257,259,262,328,331,332],
         '辅音音素（2）|齿龈|齿龈|圆唇|唇齿化齿龈|齿龈–前软腭|软腭化齿龈|小舌化齿龈|〔舌尖〕龈后|〔舌尖〕龈后|圆唇|软腭化舌尖龈后|软腭化舌尖龈后|舌尖硬腭|舌尖硬腭|圆唇|龈后硬腭|过度圆唇龈后硬腭|前突唇龈后硬腭|软腭化龈后|前突唇软腭化龈后|前腭|双唇化前腭|前腭圆唇|硬腭|唇齿化硬腭|硬腭|硬腭|圆唇')
    assert objects[81][328].get('transform')==objects[81][259].get('transform')
    edits[81,328]=(0,len(raw(81,328)),'','原图 PALATA 与 PALATAL 同位，已合并至硬腭表头',None)
    many(82,[49,50,51,52,53,54,56,61,62,63,64,134,138,139,142,143,144,149,152,153,156,162,164,165,171,175,176,182,192,198,199,205,211,212,283],
         '硬腭|圆唇|后腭|圆唇|小舌化硬腭|后腭|前软腭|前软腭|圆唇|龈后前软腭|圆唇|软腭–齿／齿龈|软腭–双唇|唇齿化软腭|软腭前部|软腭前部|圆唇|软腭|软腭|圆唇|小舌龈后化软腭|小舌|小舌|圆唇|咽化小舌|咽化小舌|圆唇|前咽|咽|咽|圆唇|喉|喉|圆唇|辅音音素（3）')
    # In 10.1 the final qualifier can be a distinct command. In particular,
    # the r. of places 4.4 and 9.6 is a print variant of rounded.
    for page,indices in ((81,[93,166,182,201,331]),
                         (82,[49,51,61,63,143,152,156,164,175,198,211])):
        for k in indices:
            assert objects[page][k].get('transform').split()[-2]==objects[page][k+1].get('transform').split()[-2]
            join_header(page,k,[k+1],edits[page,k][2]+'圆唇')
    many(118,[1,3,5,7],'近音|半边音|边近音|边化近音')
    many(136,[2,3,5],'无沟|有沟|半有沟')
    many(144,0,'前腭|硬腭|后腭|前软腭|软腭前部|软腭|软腭化齿龈|软腭化齿龈圆唇|前腭圆唇|硬腭圆唇|后腭圆唇|前软腭圆唇|软腭前部圆唇|软腭圆唇|小舌化软腭圆唇|狭音|半狭音')
    many(144,18,'近音|半近音|半边音|高元音音素')
    many(146,[1,3,5,7,9,11,13,14,15,16,17],'近音|半边音|半近音|（双侧）边近音|半单侧边近音|边化近音|单侧边近音|单侧狭边音|（无沟）|狭音|有沟狭音')
    many(147,[1,4,5,15,16,17,18,20,22],'近音|半|近音|（无沟）塞|半狭音|有沟塞|半狭音|（无沟）半|有沟半')
    many(147,26,'半边音|（近音）|边音|（近音）|边化|近音|单侧边音|（近音）')
    many(147,[35,36,38,39,40,41,42,43,44,45,46,47,50,51,52,53,54,56,60,61],
         '单侧边|半狭音|单侧边|狭音|（无沟）|狭音|有沟|狭音|（无沟）半|狭音|有沟半|狭音|（无沟）|塞狭音|有沟|塞狭音|（无沟）半|有沟半|半塞音|塞音')
    for k in (21,23,55,57):prefix(147,k,'塞狭音','\U000f0492')
    put(147,74,'按时长比例',lo=2)
    put(147,76,'按持阻松紧',lo=3)
    many(162,[32,33,49,50,69,81,100,119,151,155,159,175,195,196],
         '（英国媒体英语）|（英国英语）|（美国英语和英国英语）|（葡萄牙本土葡语）|（法语）|（德语）|（汉语）|（缅甸语）|（朝鲜语）|（日语）|冰岛语|（印地语）|意语|地方音')
    # Entries span several PDF commands and, for ten long definitions, two physical baselines.
    for i,cols in ((171,(103.298,328.463)),(172,(91.064,316.229))):
        f=figs[i]
        for m in f['marks']:
            r=cells[m]
            c=int(r['table_column'])-1
            members=[k for k,t in enumerate(objects[i]) if int(r['first_seq'])<=int(t.get('data-s'))<=int(r['last_seq'])]
            left=cols[c]
            desc=[k for k in members if float(objects[i][k].get('x').split()[0])>=left-.2]
            assert desc and (m not in aligned or abs(float(objects[i][desc[0]].get('x').split()[0])-left)<1.5),(i,m,members,desc,left)
            if m in aligned and not re.search('[一-龥]',tr(m)):continue
            for n,k in enumerate(desc):
                chinese=tr(m).split('\t')[-1] if m in aligned and not n else ''
                put(i,k,chinese,reason=origin(m) if m in aligned else '释义并入上一行',width=(f['box'][2]-4 if c else cols[1]-33)-left)
    many(182,[0,1,2,12],'意大利语|印地语|世界语|英语')
    many(186,[12,15,18,19,20,21,22,23,24,25,26,27,28,29,30],
         '1+2 语调群|1 前调段|2 调段|A 调核前音节|B 调核音节|C–D 调尾|C 内部调核后音节|D 末尾调核后音节|a–b 起首非重读音节|c 第一个前调段重读音节|d–e 第一组重音间音节|f 前调段重读音节|g–h 重音间音节|i 最后一个前调段重读音节|j 最后一个重音间音节')
    many(187,[0,2,4,6],'疑问|正常|强调|祈使')
    for i,v in [(188,'完结 悬置 疑问 接续'),(189,'减弱的完结调段 减弱的悬置调段 减弱的疑问调段'),(190,'加强的疑问调段 加强的完结调段')]:
        for k,name in enumerate(v.split()):prefix(i,k,name,'\U000f010b')
    for k,word in ((0,'低位插入语'),(6,'中位插入语'),(12,'引语')):
        put(191,k,word,width=52 if k!=12 else 36)
        if k!=12:put(191,k+1,'')
        prefix(191,k+(2 if k!=12 else 1),'','\U000f0135')
    many(196,[8,9,10,11,15,16,17],'正常|抬升|抬升并|先升后降|降低|扩展|压缩')
    many(197,[0,3,8,13,14,15,16,18,20,23,35],
         '5. 弱清声|6. 弱浊声|7. 中间发声|耳语|气声|耳语声|1. 呼吸|2. 闭塞|3. 清声|4. 正常浊声|8. 混合发声')
    many(198,[0,2,8,11],'9. 嘎裂声|10. 假声|11. 紧声|12. 粗声')
    many(199,[15,17,28,38,40,42,49],'正常|实际活动范围的合并区域|压缩|舌背后部|舌根|舌背中部|舌背前部')
    for k,name in [(37,'受限'),(61,'缩减')]:prefix(199,k,name,'\U000f0193')
    many(201,[1,2],'张口时的正面观|1 正常')
    for k,name in [(3,'2 咽峡化'),(4,'3 喉头抬高的侧面观'),(5,'4 喉头降低的侧面观')]:prefix(201,k,name,'\U000f018d')
    many(203,0,'正常音区|“黑人嗓音”的音区|重新归一化的音区')
    for i,axes,starts in [(204,[0],[3]),(205,[79,102,114],[82,93,105]),(206,[88,100],[79,91])]:
        for k in axes:put(i,k,'−　共鸣　+')
        for start in starts:
            assert len(objects[i][start:start+8])==8
            for k,ch in enumerate(['','','','声','区','','','']):
                put(i,start+k,ch,reason='纵轴 REGISTER',width=9)
    seen=set()
    for i in (205,206):
        for k,t in enumerate(objects[i]):
            if m:=re.match(r'\s*(\d+)\s+',t.text):
                no=int(m[1])
                v=voices[no-1]
                assert int(v['编号'])==no and v['图号']==figs[i]['label'] and no not in seen
                seen.add(no)
                zh=str(no)+'　'+v['中文']
                if no==34:zh+='（有时也用假声）'
                put(i,k,zh,reason='zh-14-voices.tsv 第 '+str(no)+' 项',width=figs[i]['box'][2]-float(t.get('x').split()[0])-4)
    assert len(seen)==65
    many(228,[4,30,31],'晚期|中期|早期')
    put(246,39,'（词尾写',lo=raw(246,39).rindex('('))
    put(246,81,'（但',hi=raw(246,81).index(' '))
    put(246,95,'“零”')
    for k,v in [(108,'（中平调）'),(114,'（低平调）'),(120,'（中降调）')]:
        put(246,k,v,lo=raw(246,k).rindex('('))
    put(246,124,'从中音高降到低音高',width=128)
    many(256,[35,36],'晚期|帝国时期')
    many(265,[34,35],'早期|晚期')
    many(270,[9,10],'只列辅音音位|也列辅音条件音素')
    return edits


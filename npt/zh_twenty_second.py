"""The two PDFs of chapter 22 form one continuous WPS source."""
import re

PICTURES=(15,17,18,21,24,26,27,29,31,32,34,36,38,40,42,44,46,48,50,52,55,57,59,61,64,
          66,68,70,72,74,75,77,79,80,82,84,86,88,220,222,223,226,228,230,232,234,236,
          238,241,243,245,247,249,251,253,255,258,260,261,263,265,268,270,271,273,275,
          277,279,282,285,287,289,291,293,295,297,298,300,302,303,305,307,308,310,312,
          313,315,317,318,320,322,323,325,327)
EMPTY={95,119,134,140,143,161,162,167,171,182,183,184,185,186,206,207}
ORDER=[i for i in range(1,328) if i not in EMPTY and i not in PICTURES]
PLATES={}
for n in PICTURES:
    PLATES.setdefault(max(i for i in ORDER if i<n),[]).append(n)
assert len(ORDER)==217 and len(PICTURES)==94

# Protect entire examples including the typographic transliteration, breathing,
# length and accent marks. In the paradigm only 'but' is running English.
SPECIAL={
    10:r'Tevfik Esen.',
    13:r'NC(?= or)|(?<=or )N..',
    14:r'flozis|floris',
    16:r'ζ|Vn...f, Vn...s|http://[^ ]+',
    20:r'fil....m|.nt.gr.m|d.c.d.t',
    22:r'hab.re|Rōma',
    23:r'ōtium|piscem|lignum|Cyrus|Chiron',
    63:r'a /a, aː/.*?(?= \(and)|f /φ/.*(?=\.$)',
    212:r'^\S+',
    213:r'^¹|ζ|‹←›|\U000f0c3d|ψ|ξ',
    214:r'^²| .Α.(?= \()|ᾆ|Αἶ, .ἶ|ᾳ, ῃ, ῳ|‹.›|ῥᾴων .*(?=\.$)',
    215:r'Vϊ, .*?\]|Vϋ, .*?\]|.?, υ(?= \()|ἀΐ.*?\]|ἱρήϊον .*(?=\.$)',
    216:r'V.V .+?(?=, even)|ε.V, .+?(?=; and)|ουV .+?(?=\. Whereas)|., υ, ου|\(C\).+?(?= ‹bow)| .\u03afος .+?(?= ‹life)',
    217:r'(?<=›, ). .+?(?=, or ‹smooth›|\)–)|(?<=one: ).+?(?=\. Usual)|(?<=long )., ., υ|(?<=with, )., ., .|(?<=›: ).+?(?=\. Let)|(?<=except for ).+?(?=, doubled)|(?<=geminated: ).+(?=\.$)',
    221:r'.υ, ευ',
    224:r'ου|ῃ, ᾳ, ῳ',
    225:r'(?<=grapheme ).|.....εύς|ζ|\U000f03ce|., ., .(?= are /f)|ψ, ξ|‘',
    229:r'Ge.ez',
}
BASIC=r'\[(?![^\[\]]*§)[^\[\]]*\]|(?<![a-zA-Z])/(?!/)[^/]+/'


def ranges(i,text):
    if i==130:
        yield 0,text.index(' (')
        yield text.index('ς'),text.index('ς')+1
    elif i==163:
        yield text.index(' ')+1,text.index(')')
    elif i in (172,190,196,202):
        yield 0,text.index(' ‹' if i==172 else ' (')
    elif i==208:
        return
    elif 89<=i<=209:
        yield 0,len(text)
    elif i in (210,211):
        k=text.index('but')
        yield 0,k
        yield k+3,len(text)
    elif i!=9:
        pattern=(SPECIAL[i]+'|' if i in SPECIAL else '')+BASIC
        for m in re.finditer(pattern,text):
            yield m.span()


def phonetics(i,text):
    # These glyphs are prose: a ligature for "eg", punctuation, and an l in
    # "only"/"also" typeset with the same font as the transcriptions.
    if i in (14,20,22,23,225,326):
        text=text.replace('\U000f0343','')
    if i in (47,63):
        text=text.replace('\U000f0b0e','')
    if i in (22,78):
        text=text.replace('on\U000f011fy','only').replace('a\U000f011fso','also')
    return text


NOTES=(2,9,10,13,20,53,54,87,218,250,266,278,292,294,301,304)
SECTIONS=(2, 5, 8, 13, 16, 19, 22, 25, 28, 30, 33, 35, 37, 39, 41, 43, 45, 47, 49, 51, 53, 54, 56, 58, 60, 62, 65, 67, 69, 71, 73, 76, 78, 81, 83, 85, 87, 219, 221, 224, 227, 229, 231, 233, 235, 237, 240, 242, 244, 246, 248, 250, 252, 254, 256, 259, 262, 264, 266, 269, 272, 274, 276, 278, 280, 284, 286, 288, 290, 292, 294, 296, 299, 301, 304, 306, 309, 311, 314, 316, 319, 321, 324, 326)
TOPICS=dict(zip((*(f'22.0.{j}' for j in range(1,4)),*(f'22.{j}' for j in range(1,82))),(
    '构拟的依据','怎样读出古代的声音','收录范围和次序','古拉丁语','古典拉丁语','帝国时期拉丁语',
    '意大利教会拉丁语','古威尼托语','奥斯坎语','法利斯克语','古翁布里亚语','布匿语',
    '伊特鲁里亚语','加利西亚－葡萄牙语','古西班牙语','莫扎拉布语','古奥克语','古法语',
    '原始凯尔特语','高卢语','康沃尔语','原始日耳曼语','古英语','中古英语',
    '早期现代英语','哥特语','古撒克逊语','古东法兰克语','古高地德语','中古高地德语',
    '古诺尔斯语','原始波罗的语','古普鲁士语','原始斯拉夫语','古教会斯拉夫语','古俄语',
    '古希腊语','希腊化时期希腊语','拜占庭希腊语','意大利“学院派”希腊语','原始班图语','吉兹语',
    '古埃及语','原始闪米特语','腓尼基语','古典阿拉米语','埃兰语','苏美尔语',
    '阿卡德语','古阿拉伯语','《圣经》希伯来语','提比里亚希伯来语','塞法迪希伯来语','吕底亚语',
    '早期弗里吉亚语','赫梯语','古典亚美尼亚语','古格鲁吉亚语','尤比克语','原始伊朗语',
    '阿维斯陀语','中古波斯语','早期原始印欧语','晚期原始印欧语','梵语','巴利语',
    '古泰卢固语','古泰米尔语','共同吐火罗语','古典蒙古语','上古汉语','中古汉语',
    '早期官话','上古日语','阿伊努语','中古朝鲜语','原始南岛语','原始台语',
    '古爪哇语','原始阿尔冈昆语','原始阿萨巴斯卡语','阿兹特克语','奥尔梅克语','玛雅语',
),strict=True))

def label(key):
    section=max(n for n in SECTIONS if n<=int(key[1:]))
    title=list(TOPICS)[SECTIONS.index(section)]
    return '§'+title+' '+TOPICS[title]+' 音系图'

def image_height(key,index,default):
    # In the parallel edition keep the Latin sequence on one page and
    # leave room for Cornish on the page that starts with Gaulish.
    limits={'D16':(178,197),'D39':(193,),'D41':(217,),'D47':(180,),'D49':(175,),
            'D244':(207,),'D246':(222,),'D248':(181,),'D250':(172,),
            'D269':(71,91),'D272':(235,),'D274':(186,),'D276':(170,)}
    return limits[key][index] if key in limits else default

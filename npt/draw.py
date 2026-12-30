"""New geometry in a 1000-unit em. Paths consist of move, line and cubic commands."""
from math import hypot
def polygon(*points):
    return [('m',points[0])]+[('l',p) for p in points[1:]]
def rect(x0,y0,x1,y1):
    return polygon((x0,y0),(x0,y1),(x1,y1),(x1,y0))
def stroke(a,b,t=44):
    dx,dy=b[0]-a[0],b[1]-a[1]
    r=t/2/hypot(dx,dy)
    x,y=-dy*r,dx*r
    return polygon((a[0]+x,a[1]+y),(b[0]+x,b[1]+y),(b[0]-x,b[1]-y),(a[0]-x,a[1]-y))
def paths(points,t=44):
    return sum((stroke(a,b,t) for a,b in zip(points,points[1:])),[])
# Hand-drawn labiodental flap. Preserve the slanted right hook and v foot.
def flap():
    return 486,[
        ('m',(4,407)),('c',(59,400,135,402,183,408)),('l',(188,386)),
        ('c',(142,378,147,371,160,330)),('l',(242,115)),
        ('c',(258,153,280,223,300,298)),('c',(333,428,376,486,433,486)),
        ('c',(464,486,483,466,483,443)),('c',(483,418,464,397,444,397)),
        ('c',(425,397,407,415,389,404)),('c',(361,389,341,323,319,253)),
        ('l',(230,2)),('c',(224,-16,196,-21,189,0)),('l',(63,325)),
        ('c',(48,366,36,383,1,384))]
# Contours of chapter 12. The vertical placement distinguishes the registers.
TONES={
  1124: [(26,-122),(145,568)],1130:[(12,314),(102,551),(190,314)],
  2808: [(-20,550),(115,550),(164,305)],
  2965: [(24,145),(114,-100),(206,145)],2966:[(24,-111),(114,122),(206,-111)],
  2967: [(24,561),(114,322),(206,561)],2968:[(26,570),(132,-91),(212,177)],
  2969: [(16,126),(142,126),(192,-112)],2970:[(20,307),(69,552),(200,552)],
  2971: [(20,-113),(69,126),(200,126)],2972:[(24,561),(72,318),(198,318)],
  2973: [(24,144),(72,-101),(198,-101)],2974:[(15,548),(119,548),(228,-122)],
  2975: [(22,570),(157,-100),(260,-100)],2976:[(22,-122),(134,536),(220,278)],
  2977: [(15,-100),(120,-100),(251,570)],2978:[(22,-121),(128,548),(242,548)]}
def tone(i):
    p=TONES[i]
    if i==1124:return 192,paths(p,44)
    width=202 if i in (1130,2965,2966,2967) else 255 if i in (2968,2976) else 246 if i in (2974,2975,2977,2978) else 208
    return width,paths(p,44)+rect(p[1][0]-18,p[1][1]-17,p[1][0]+18,p[1][1]+17)
def variant(i):
    if i==1379:return 0,rect(70,-125,325,-81)+rect(70,-235,325,-191)
    if i==965:return flap()
    if i in TONES:return tone(i)
    if i in (815,816,817,819):
        # Spacing accents in FIRST and §7.32 have tapered strokes. Preserve
        # their advances and the separate zero-advance combining marks.
        from finish_draw import contour
        from phone_draw import line as L,curve as C
        if i==815:
            return 220,contour(L(29,449),L(110,607),C(126,639,145,649,171,628),
                               C(180,620,191,611,191,603),C(191,593,187,587,174,572),L(46,438))
        if i==816:
            return 220,contour(L(204,449),L(187,438),L(44,572),
                               C(28,586,26,596,26,603),C(26,615,34,621,43,628),C(72,649,89,636,106,607))
        if i==817:
            return 282,contour(L(21,491),L(21,543),L(273,543),C(277,538,281,530,281,518),C(281,507,278,496,273,491))
        return 280,contour(L(137,547),C(121,529,119,527,106,548),L(37,653),L(17,643),
                           L(90,470),C(102,441,117,446,134,468),L(259,641),
                           C(256,653,247,657,239,655))
    if i in (2304,2321,2415):
        # Contextual variants of an over/under tie, with original short advance.
        y={2304:552,2321:726,2415:-204}[i];s=-1 if i==2415 else 1
        return (0 if i==2415 else 12),[
            ('m',(-332,y)),('c',(-188,y+s*178,188,y+s*178,332,y)),
            ('l',(282,y)),('c',(144,y+s*109,-144,y+s*109,-282,y))]
    assert i in (1575,2327,2416,2560)
    y=700 if i in (2416,2560) else -475
    rule=y if i in (2416,1575) else y+132
    return 261,rect(110,y,150,y+172)+rect(18,rule,242,rule+40)
def extras():
    for c,tip,tail in ((0xa71b,733,306),(0xa71c,306,733)):
        shoulder=tip+(-143 if tip>tail else 143)
        yield c,0,rect(159,min(tip,tail),201,max(tip,tail))+paths([(63,shoulder),(180,tip),(297,shoulder)],42)
    # Stress-independent level tone letters U+02E5..U+02E9. The source chart
    # drew horizontal segments and vertical stems as different text objects.
    for i,y in enumerate((631,451,270,89,-91)):
        yield 0x2e5+i,424,rect(330,-118,381,656)+rect(26,y-25,336,y+25)
    for c,pts in {
        0x300:[(130,661),(248,497)],0x301:[(145,497),(263,661)],
        0x302:[(64,481),(197,653),(330,481)],0x30c:[(64,652),(197,480),(330,652)],
        0x32c:[(70,-65),(197,-225),(324,-65)],0x32d:[(70,-225),(197,-65),(324,-225)],
    }.items():
        yield c,0,paths(pts,46)
    yield 0x304,0,rect(61,513,332,560)
    for c,x in [(0x30b,104),(0x30f,-104)]:
        yield c,0,stroke((125,489),(125+x,658))+stroke((260,489),(260+x,658))
    yield 0x320,0,rect(60,-181,334,-136)
    yield 0x346,0,rect(65,564,328,606)+rect(65,478,106,568)+rect(287,478,328,568)
    for c,pts in {
        0x1dc4:[(27,504),(236,504),(343,665)],
        0x1dc5:[(27,665),(134,504),(343,504)],
        # MAIN p.20 §7.28: the last line also shows the inverse zigzag.
        0x1dc6:[(27,665),(236,665),(343,504)],
        0x1dc7:[(27,504),(134,665),(343,665)],
        0x1dc8:[(22,629),(132,500),(244,629),(352,500)],
        0x1dc9:[(22,500),(132,629),(244,500),(352,629)],
    }.items():
        yield c,0,paths(pts,37)

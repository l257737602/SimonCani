"""Additional forms from MAIN 146–227, in upstream design units.

Use original 001 components where possible. Diagrams, italic letters, the
two small arrows and geometric marks have independent drawing routines.
These recipes require only the fork's SFD. All addresses remain provisional.
"""
import math
from phone_draw import move, line as L, curve as C, shift
from series_draw import tools_for

WIDTHS = {
    1577:552, 2779:292, 2781:426, 2782:521, 2784:405, 2799:688,
    2803:311, 2812:311, 2838:291, 2845:292, 2871:621, 2872:621,
    2873:621, 2874:621, 2877:576, 2881:664, 2929:447, 2936:142, 2937:142,
    3079:552, 3083:460, 3084:336, 3085:348, 3088:501, 3089:519, 3090:802,
    3091:540, 3095:552, 3096:594,
}
DRAWN = {2779,2782,2803,2812,2845,2936,2937,3083,3084,3085,3088,3095,3096}


def polygon(*pts):
    return [move(*pts[-1])] + [L(*p) for p in pts]


def rect(x,y,w,h):
    return polygon((x,y),(x,y+h),(x+w,y+h),(x+w,y))


def rounded_bar(x,y):
    return [move(x,y), C(x-10,y+15,x-10,y+36,x,y+52), L(x+240,y+52),
            C(x+250,y+36,x+250,y+15,x+240,y), L(x,y)]


def tick(x,y):
    # Small caron slanted to sit on the italic vowels.
    return [move(x,y), C(x-11,y,x-17,y+5,x-21,y+20), L(x-93,y+193),
            C(x-94,y+200,x-82,y+207,x-73,y+203), L(x-4,y+98),
            C(x+5,y+79,x+10,y+77,x+26,y+97), L(x+128,y+205),
            C(x+135,y+210,x+149,y+201,x+148,y+191), L(x+24,y+18),
            C(x+16,y+6,x+12,y,x,y)]


def italic_i():
    stem = [
        move(49,-14), C(23,-14,16,2,26,24), L(144,324),
        C(151,342,151,348,137,342), C(118,336,80,313,57,290),
        C(49,290,41,298,42,308), C(93,365,164,407,210,407),
        C(233,407,235,387,223,353), L(113,69),
        C(103,43,111,43,132,53), C(157,65,195,99,222,122),
        C(230,122,239,115,239,105), C(190,46,101,-14,49,-14)]
    dot = [move(122,482), C(66,482,69,578,130,578),
           C(192,578,183,482,122,482)]
    return stem+dot+shift(dot,172)


def italic_u():
    return [
        move(85,-14), C(42,-14,32,10,50,70), L(134,313),
        C(145,346,137,353,112,335), C(86,318,55,290,37,273),
        C(30,272,21,278,19,289), C(65,349,157,407,195,407),
        C(217,407,233,400,227,377), L(124,86),
        C(114,54,121,42,149,57), C(217,101,316,223,368,312),
        C(390,348,400,394,413,401), C(432,405,461,396,465,383),
        L(358,74), C(348,41,364,43,384,59), C(413,80,445,108,463,127),
        C(474,126,481,119,482,112), C(435,42,354,-14,305,-14),
        C(288,-14,273,-2,277,21), L(339,204), L(337,205),
        C(261,110,147,-14,85,-14)]


def wave(x,base,count,start_side=0):
    # Thin continuous ribbon, one half cycle per 38 units.
    def side(offset):
        points = [(x+offset+12,base)]
        if start_side:
            r=x+offset+(0 if start_side<0 else 24)
            points=[(r,base-19),(r,base-7),(r+(4 if start_side<0 else -4),base),*points]
        for j in range(count):
            y = base+38*j
            left,right = x+offset,x+offset+24
            if j%2 == int(start_side>0):
                left,right = right,left
            points.extend([(left,y),(left,y+19),(left,y+19),
                           (left,y+32),((left*2+right)//3,y+38),
                           (x+offset+12,y+38)])
        return points
    def segments(points):
        return [C(*(points[i]+points[i+1]+points[i+2])) for i in range(1,len(points),3)]
    a,b=side(0),side(10)[::-1]
    return [move(*a[0]),*segments(a),L(*b[0]),*segments(b),L(*a[0])]


# The earlier wave cells and the later dot cells use different symbols
# for the same phonation types. Keep each series independently addressable.
BRACKETS = {403:294,404:360}
EXTRA_CELLS = {717,718,725,*range(2790,2795),*range(3062,3073)}
CELLS = EXTRA_CELLS | {2803,2812}
WIDTHS.update({n:311 for n in EXTRA_CELLS})
DRAWN.update(EXTRA_CELLS)


def frame(sid):
    # A 23 unit overhang makes adjacent cells share a single boundary.
    if sid in (2812,3070):
        return rect(0,-229,334,1012)+rect(311,-204,-288,963)
    if sid in (2803,3069,3072):
        return (polygon((0,-139),(0,696),(54,696),(54,672),(23,672),
                        (23,-115),(54,-115),(54,-139))+
                polygon((334,696),(334,-139),(280,-139),(280,-115),
                        (311,-115),(311,672),(280,672),(280,696))+
                rect(141,-139,54,24)+rect(141,672,54,24))
    return rect(0,-138,334,834)+rect(311,-113,-288,785)


def voice_box(sid):
    ops=frame(sid)
    levels={717:(-32,83,210,336,459,587),718:(270,416,561),
            2803:(-45,82,209,329),2812:(-120,-15,95),
            3069:(-36,71,178,277),3070:(-120,-21,82),
            3071:(-46,49),3072:(-46,49,137)}
    for y in levels.get(sid,()):
        ops += rect(36,y,264,18)
    if sid in (718,2791):
        ops += rect(46,137,241,37)
    if sid in (3062,3063,3071):
        ops += rect(39,{3062:154,3063:137,3071:131}[sid],255,37)
    # Voicing at the end, on the two edges, at the start, or in the middle.
    active = {2792:(2,3),2793:(0,3),2794:(0,1),
              3065:(2,3),3066:(0,3),3067:(0,1),3068:(1,2)}.get(sid,range(4))
    for col in active:
        x=(50,118,186,247)[col]
        dy=0 if col<2 else -2
        if sid==2812:
            ops += wave(x,182+dy,14)
        elif sid==2803:
            ops += wave(x,427+dy,5,1)
        elif 2790<=sid<=2794:
            if col==0:
                x+=3 if sid==2793 else 1
            if sid==2791:
                ops += wave(x,-64+dy,4) + wave(x,240+dy,10,-1)
            else:
                ops += wave(x,-64+dy,18)
        elif sid>=3062:
            ys=[580,508,436,365,293,221,147,75,3,-68]
            if sid==3062:
                ys.remove(147)
            if sid>=3069 or sid==3063:
                ys=ys[:{3063:6,3069:4,3070:8,3071:6,3072:6}[sid]]
            cx=(62,131,200,270)[col]
            dot=[move(0,25), C(14,25,25,14,25,0), C(25,-14,14,-25,0,-25),
                 C(-14,-25,-25,-14,-25,0), C(-25,14,-14,25,0,25)]
            for y in ys:
                ops += shift(dot,cx,y+25+(86 if sid==3070 else 0))
    return ops


def asterisk():
    # Six softened rays. Upright at 12 o'clock.
    path = []
    for j in range(6):
        angle = -math.pi*j/3
        reach = (0,3,3,2,3,3)[j]
        def point(u,v):
            v += round(reach * v / 165)
            return (round(293+math.cos(angle)*u-math.sin(angle)*v),
                    round(474+math.sin(angle)*u+math.cos(angle)*v))
        path += [C(*point(-9,76),*point(-37,130),*point(-37,163)),
                 C(*point(-37,212),*point(36,212),*point(36,163)),
                 C(*point(36,130),*point(9,69),*point(8,14))]
    return [move(285,488)]+path


def draw_phonic(sid,donors):
    a,_,ring = tools_for(donors)
    if sid in (1577,3079):
        ops = a(22380,0,36)
        if sid==1577:
            ops += rounded_bar(164,-196)
        else:
            ops += polygon((157,-226),(249,-132),(166,-46),(227,-46),(279,-100),
                           (333,-46),(393,-46),(309,-133),(399,-226),(341,-226),
                           (280,-162),(218,-226))
    elif sid in (2779,2845):
        accent = [move(194,632), L(276,789), C(299,834,330,825,357,785),
                  C(357,769,344,760,310,724), L(211,621),
                  C(203,620,198,625,194,632)]
        ops = italic_i()+(accent if sid==2779 else ring(L(97,707),L(349,707),C(355,705,360,693,360,681),
                    C(360,670,355,659,351,655),L(99,655),C(88,658,88,702,97,707)))
    elif sid==2781:
        ops = a(23366,0,22)+tick(265,450)
    elif sid==2782:
        ops = italic_u()+tick(321,450)
    elif sid==2784:
        ops = a(27854,0,18,1)+ring(a(27854,23,39),L(178,141),a(27854,45,67),L(208,264))
    elif sid==2799:
        ops = a(25207,0,70)+a(22815,0,18,127)
    elif sid in CELLS:
        ops = voice_box(sid)
    elif sid==2838:
        ops = a(27304,0,29)+a(26797,23,32,-1)
    elif sid in (2871,2872,2873,2874):
        # §11.22, contour directions are significant.
        foot = [(245,-139),(377,-139),(377,-47),(417,-47),
                (417,-270),(377,-270),(377,-178),(245,-178)]
        if sid==2872:
            foot = [(703-x,y) for x,y in reversed(foot)]
        if sid>=2873:
            foot = [(528+y,148-x) for x,y in foot]
            if sid==2874:
                foot = [(x,-366-y) for x,y in reversed(foot)]
        ops = a(24738,0,24)+polygon(*foot)
    elif sid in (2877,2881):
        ops = (a(27840,0,35) if sid==2877 else a(27899,0,49))+rect(281 if sid==2877 else 329,-270,50,205)
    elif sid==2929:
        ops = a(22815,18,72)+a(27534,29,37,78)
    elif sid in (2936,2937):
        arrow = ring(L(-1,305), C(0,310,2,314,7,315), L(131,248),
                     C(135,240,135,231,131,223), L(7,156),
                     C(3,157,0,161,-1,167), L(46,226),
                     C(51,232,55,235,59,237), L(47,245))
        ops = arrow if sid==2936 else shift(arrow,-2,-303)
    elif sid==3083:
        ops = ring(L(37,0), L(205,378), C(223,423,252,423,271,379),
                   L(426,0), L(379,0), L(255,335), L(255,-1), L(220,-1),
                   L(220,337), L(85,0))
    elif sid==3084:
        upper = ring(C(131,284,83,344,34,384), L(83,384), C(123,349,154,306,171,273),
                     C(191,309,220,352,257,383), L(307,383), C(257,345,210,285,171,219))
        ops = upper+[(op,tuple((340 if i%2==0 else 383)-v for i,v in enumerate(vals)))
                     for op,vals in upper]
    elif sid==3085:
        upper = ring(C(40,382,71,383,74,376), C(81,311,120,287,173,287),
                     C(229,287,261,312,272,376),
                     C(278,382,300,383,304,376), C(305,291,249,233,174,233),
                     C(95,233,40,291,40,376))
        ops = upper+[(op,tuple((344 if i%2==0 else 380)-v for i,v in enumerate(vals)))
                     for op,vals in upper]
    elif sid==3088:
        ops = ring(L(223,184), C(150,214,98,203,58,135),
                   C(49,125,37,129,37,141), C(60,255,122,297,254,246),
                   L(352,439), L(399,415), L(299,231), C(360,207,427,218,437,283),
                   C(441,293,458,291,458,278), C(458,166,398,133,267,168),
                   L(170,-22), L(123,1))
    elif sid==3089:
        # Three denasalized letters. Insert a continuous horizontal bar
        # in the original stems, then close the new upper counters.
        ops = ring(a(22351,1,15),L(373,174),L(179,174),a(22351,23,37),
                   L(105,174),L(35,174),L(35,220),L(105,220),a(22351,37,51),
                   L(447,220),L(517,220),L(517,174),L(447,174),L(447,-27))
        ops += ring(a(22351,19,23),L(179,220),L(373,220))
    elif sid==3090:
        ops = ring(a(23342,2,17),L(702,220),L(771,220),L(771,174),L(702,174),
                   a(23342,25,38),L(628,174),L(437,174),a(23342,41,54),
                   L(363,174),L(172,174),a(23342,60,74),L(98,174),L(29,174),
                   L(29,220),L(98,220),L(98,287))
        ops += ring(a(23342,88,92),L(172,220),L(363,220))
        ops += ring(a(23342,96,100),L(437,220),L(628,220))
    elif sid==3091:
        ops = ring(a(23506,1,14),L(366,174),L(172,174),a(23506,17,31),
                   L(98,174),L(29,174),L(29,220),L(98,220),a(23506,37,51),
                   L(440,220),L(511,220),L(511,174),L(440,174))
        ops += ring(a(23506,59,63),L(172,220),L(366,220))
    elif sid==3095:
        ops = (polygon((197,112),(368,112),(284,-29))+
               polygon((196,303),(283,444),(367,303))+
               polygon((384,291),(525,207),(384,120))+
               polygon((179,121),(38,208),(179,292)))
    elif sid==3096:
        ops = asterisk()
    else:
        raise KeyError(sid)
    return WIDTHS[sid],ops

"""Add only project SFD outlines, new pen designs and their compositions."""
from functools import lru_cache
from finish_draw import draw_finish,transform
from scope_draw import greek
from phone_draw import shift
import demo_draw,script_draw,text_draw
from print_map import ALL,EXTRA_CAPITAL
from print_parts import DONOR,WIDTHS

assert ALL==WIDTHS.keys()
assert ALL==DONOR.keys()|script_draw.PENS.keys()|script_draw.MARKS.keys()|demo_draw.PENS.keys()|text_draw.PENS.keys()|{700}
def origin(s):
    if s in DONOR:return f'{DONOR[s][0]:03}-print'
    if s in script_draw.MARKS:return 'print-composed'
    return 'print-drawn'

def produce(donors):
    @lru_cache(None)
    def part(s):
        if s in DONOR:
            file,n,dx,dy,*k=DONOR[s]
            ops=donors[f'{file:03}']['NameMe.'+str(n)][1]
            return transform(ops,*(k or (1,1)),dx,dy)
        if s==695:return draw_finish(s,donors)[1]
        if s in text_draw.PENS:return text_draw.text_ink(s)
        if s in demo_draw.PENS:return script_draw.knots(demo_draw.PENS[s])
        return script_draw.script(s,lambda base:list(part(base)))
    return part

def append_forms(p,donors,add):
    part=produce(donors)
    for s in sorted(ALL):
        add(p.rows[s]['cp'],WIDTHS[s],part(s))
    # A spacing breathing and circumflex precede capital Alpha in the PDF.
    # Its actual origin is 89 units before the capital, not one full advance.
    add(ord(EXTRA_CAPITAL),89+WIDTHS[3135],greek(3134)+shift(part(3135),89))
    # Intermediate NFC compositions. Without these, shaping a decomposed
    # three- or four-codepoint sequence can stop after the first mark.
    def combined(ch,base,*marks):
        ops=list(part(base))
        for mark,x,y in marks:ops+=shift(script_draw.sign(mark),x,y)
        add(ord(ch),WIDTHS[base],ops)
    combined('ἆ',469,('wave',187,664),('small',248,450))
    combined('ἰ',697,('smooth',112,442))
    combined('ῶ',1384,('wave',223,497))
    combined('ὠ',1384,('smooth',265,442))
    add(ord('ὢ'),WIDTHS[1384],part(1384)+shift(script_draw.sign('smooth'),188,442)+shift(greek(3125),254))
    add(ord('Ἀ'),89+WIDTHS[3135],shift(greek(3121),74)+shift(part(3135),89))

import sys,re,random,json,time
sys.path.insert(0,'npt')
from scan import *
import script_draw, demo_draw
from match import image, ImageChops
from PIL import Image
random.seed(12)
shapes=read(WORK/'shapes.json')
def run(index,s,string,custom=None,step=1):
    k=.35
    width=shapes[s]['width'];left=width/2
    dims=(int((width+450)*k),int(1500*k))
    def picture(ops):return image(ops,k,dims,origin_x=left)
    goal=picture(shapes[s]['ops'])
    a=goal.histogram()[-1]
    def score(word):
        ops=custom(word) if custom else script_draw.knots(word)
        img=picture(ops)
        n=img.histogram()[-1]
        dif=ImageChops.logical_xor(goal,img).histogram()[-1]
        return 1-dif/(a+n)
    pieces=re.split(r'(-?\d+)',string)
    initial=best=score(string)
    xy=[i for i in range(1,len(pieces),2)]
    if initial>.976:return string
    for size in [11,7,4,2,1]:
        random.shuffle(xy)
        for j in xy:
            val=int(pieces[j]);target=val
            for sign in [1,-1]:
                pieces[j]=str(val+sign*size)
                value=score(''.join(pieces))
                if value>best+.00003:
                    target=val+sign*size;best=value
            pieces[j]=str(target)
    print(s,round(initial,3),round(best,3),flush=True)
    return ''.join(pieces)
start=time.time()
for index,design in enumerate((script_draw.PENS,demo_draw.PENS)):
    results={}
    for s,word in design.items():
        if s==2139:
            def withmarks(w):
                script_draw.PENS[2139]=w
                return script_draw.script(2139,None)
            results[s]=run(index,s,word,withmarks)
        else:results[s]=run(index,s,word)
        if len(results)%8==0:write(WORK/f'knots{index}.json',results)
    write(WORK/f'knots{index}.json',results)
print('time',round(time.time()-start))

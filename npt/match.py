"""Compare printed silhouettes at the same em and baseline. Scores are NOT semantics."""
import os
os.environ.setdefault('OPENBLAS_NUM_THREADS','3')
from scan import ROOT,OUT,WORK,read,write,geom
import numpy as np
from PIL import Image,ImageDraw,ImageChops
from fontTools.ttLib import TTFont
from fontTools.pens.basePen import BasePen

def fromsfd(src):
    for chunk in src.read_text(encoding='utf8').split('StartChar: ')[1:]:
        if '\nFore\nSplineSet\n' not in chunk:continue
        name=chunk.split('\n',1)[0]
        width=int(chunk.split('\nWidth: ')[1].splitlines()[0])
        pts=[]
        for line in chunk.split('\nFore\nSplineSet\n',1)[1].split('EndSplineSet')[0].splitlines():
            v=line.split()
            if len(v)>2 and v[2] in ('l','m'):pts.append((v[2],tuple(map(float,v[:2]))))
            elif len(v)>=7 and v[6]=='c':pts.append(('c',tuple(map(float,v[:6]))))
            elif v:raise ValueError(line)
        if pts: yield name,(width,pts)
class Recorder(BasePen):
    def __init__(self,gs,k):
        super().__init__(gs)
        self.k=k
        self.ops=[]
    def add(self,op,*pts):
        self.ops.append((op,tuple(self.k*a for p in pts for a in p)))
    def _moveTo(self,p): self.add('m',p)
    def _lineTo(self,p): self.add('l',p)
    def _curveToOne(self,a,b,c): self.add('c',a,b,c)
def outlines(file):
    f=TTFont(ROOT/file); gs=f.getGlyphSet();k=1000/f['head'].unitsPerEm
    for name in f.getGlyphOrder():
        p=Recorder(gs,k)
        gs[name].draw(p)
        if p.ops:yield name,(round(gs[name].width*k),p.ops)
w=np.arange(1,9)/8
mix=np.array([(1-w)**3,3*(1-w)**2*w,3*(1-w)*w**2,w**3]).T
def image(ops,scale=.105,size=(144,156),fit=False,origin_x=None):
    im=Image.new('1',size)
    if not ops:return im
    xx=[v[-2] for k,v in ops];yy=[v[-1] for k,v in ops]
    mid=(min(xx)+max(xx))/2 if origin_x is None else origin_x
    ymax,ymin=max(yy),min(yy)
    if fit:
        scale=min(scale,(size[0]-4)/(max(xx)-min(xx)+1),(size[1]-4)/(ymax-ymin+1))
        zero=size[1]/2+(ymax+ymin)*scale/2
    else:
        zero=size[1]*.69
        if max(xx)-min(xx)>size[0]/scale-4 or ymax*scale>zero-1 or ymin*scale<zero-size[1]+1:
            scale=min(scale,(size[0]-3)/(max(xx)-min(xx)+1),(zero-2)/max(ymax,1),(size[1]-zero-2)/max(-ymin,1))
    curves=[ops[i-1][1][-2:]+v for i,(k,v) in enumerate(ops) if k=='c']
    if curves: linework=iter((mix@np.array(curves).reshape((-1,4,2))).tolist())
    def addpath(contour,im):
        if len(contour)<2:return im
        on=Image.new('1',im.size)
        ImageDraw.Draw(on).polygon([(round((x-mid)*scale+size[0]/2),round(zero-y*scale)) for x,y in contour],fill=1)
        return ImageChops.logical_xor(im,on)
    section=[]
    for k,v in ops:
        if k=='m' and section:
            im=addpath(section,im);section=[]
        if k=='c': section.extend(next(linework))
        else:section.append(v)
    return addpath(section,im)
def descriptor(ops):
    return np.array(image(ops).convert('L').resize((40,44),Image.Resampling.BILINEAR)).flatten().astype(np.float32)/255
def match(shapes,orig,source):
    keys=list(source)
    b=np.stack([descriptor(t) for _,t in source.values()])
    widths=np.array([w for w,_ in source.values()])
    results=[]
    for start in range(0,len(orig),192):
        a=orig[start:start+192]
        scores=2*(a@b.T)/((a*a).sum(axis=1)[:,None]+(b*b).sum(axis=1)[None,:]+.00001)
        for offset,row in enumerate(scores):
            # Exact advance width breaks ties between visually identical shapes.
            target=shapes[start+offset]['width']
            ranked=row-0.000001*np.minimum(abs(widths-target),500)
            best=np.argpartition(-ranked,4)[:4]
            results.append([[keys[k],round(float(row[k]),6),int(widths[k])] for k in sorted(best,key=lambda x:(-ranked[x],x))])
    return results
if __name__=='__main__':
    shapes=read(WORK/'shapes.json')
    descriptors=np.stack([descriptor(s['ops']) for s in shapes])
    for key,file in [('otf','SimonCani.otf'),('phones','SimonCani 001 phones.sfd'),('graphs','SimonCani 002 graphs.sfd'),('sopho','sophonetica.ttf')]:
        glyphs=dict(fromsfd(ROOT/file) if file.endswith('sfd') else outlines(file))
        print(file,len(glyphs),flush=True)
        m=match(shapes,descriptors,glyphs)
        write(WORK/(key+'.json'),m)
        print('>= 0.99, 0.96, 0.9', [sum(x[0][1]>=t for x in m) for t in (.99,.96,.9)],flush=True)
        del glyphs

"""Domain-neutral editorial compositions; explicit relation, no fake data/edges. 1280x720."""
from semantic_scene_v51 import Scene, compile_brief, INK,MUT,NAVY,TEAL,BLUE,GREEN,ICE,WHITE,PALETTE
import math

def require(ok,msg):
    if not ok:raise ValueError(msg)

def compile_editorial(spec):
    kind=spec['layout'];s=Scene(spec.get('dark',False));s.kicker(spec.get('kicker',kind.upper()))
    # Precise editorial visual vocabulary. Different compositions preserve actual relation.
    if kind=='orbit':
        items=spec['items'];require(3<=len(items)<=6,'orbit needs 3–6 related subjects');require(spec.get('hub'),'hub missing')
        # 3-6 semantic branches: two columns flanking an anchored center; no implied sequence.
        cy=388;cx=640;s.circle(cx-84,cy-84,168,NAVY,TEAL);s.circle(cx-100,cy-100,200,None,'A8D5DD')
        s.text(cx-72,cy-48,144,96,spec['hub'],24,WHITE,True,'center',min_size=18)
        for i,it in enumerate(items):
            left=i<math.ceil(len(items)/2);idx=i if left else i-math.ceil(len(items)/2);count=math.ceil(len(items)/2) if left else len(items)//2
            y=200+(290/(count-1))*idx if count>1 else 328; y=min(y,477);center=y+60; x=54 if left else 874
            a=PALETTE[i%len(PALETTE)];s.line(427 if left else 855,center,540 if left else 740,center,'A8C9D4',1.6,i);s.line(540 if left else 740,center,540 if left else 740,cy,'A8C9D4',1.6,i);s.line(540 if left else 740,cy,556 if left else 724,cy,'A8C9D4',1.6,i)
            s.circle(x,y+4,36,a,stage=i);s.text(x,y+4,36,36,str(i+1),15,WHITE,True,'center',i);s.text(x+49,y,310,40,it['title'],22,s.ink,True,stage=i);s.text(x+49,y+43,310,68,it['detail'],15,s.muted,stage=i)
    elif kind=='timeline':
        items=spec['items'];require(2<=len(items)<=5,'timeline needs 2–5 actual ordered stages')
        gap=1200/len(items);s.line(62,354,1218,354,'B5D7E0',3)
        for i,it in enumerate(items):
            x=40+gap*i;cx=x+gap/2;a=PALETTE[i%len(PALETTE)];s.circle(cx-17,337,34,a,stage=i);s.text(cx-16,337,32,34,str(i+1),13,WHITE,True,'center',i);s.line(cx,371,cx,398,a,1.5,i)
            s.text(x+9,226,gap-18,36,it.get('period',''),15,a,True,'center',i);s.text(x+9,266,gap-18,62,it['title'],22,s.ink,True,'center',i);s.text(x+12,410,gap-24,112,it['detail'],15,s.muted,False,'center',i)
    elif kind=='layers':
        items=spec['items'];require(2<=len(items)<=5,'layers needs 2–5 hierarchy levels');h=370/len(items)
        for i,it in enumerate(items):
            y=204+h*i;a=PALETTE[i%len(PALETTE)];width=430-40*i;x=70+20*i;s.rect(x,y+6,width,h-12,a,r=.04,stage=i);s.text(x+12,y+9,width-24,h-18,it['title'],22,WHITE,True,'center',i,min_size=17);s.line(x+width+8,y+h/2,566,y+h/2,a,1.5,i);s.text(584,y+4,627,h-8,it['detail'],18,s.ink,stage=i,min_size=15)
    elif kind=='formula':
        items=spec['items'];require(2<=len(items)<=4,'formula needs 2–4 additive categories');require(spec.get('output'),'formula outcome missing')
        n=len(items);gap=48;cw=(1170-gap*(n-1))/n
        for i,it in enumerate(items):
            x=55+i*(cw+gap);a=PALETTE[i%len(PALETTE)];s.rect(x,205,cw,5,a,stage=i)
            s.text(x,221,cw,58,it['title'],25,s.ink,True,'center',i,min_size=20)
            s.text(x+8,289,cw-16,90,it['detail'],16,s.muted,False,'center',i)
            s.line(x+cw/2,391,x+cw/2,432,a,1.8,i)
            if i<n-1:s.text(x+cw,267,gap,58,'+',26,TEAL,True,'center',i)
        s.line(55+cw/2,432,1225-cw/2,432,TEAL,2.0);s.line(640,432,640,466,TEAL,2.0,arrow=True)
        s.rect(300,472,680,91,NAVY,r=.04,stage=n);s.text(320,482,640,65,spec['output'],24,WHITE,True,'center',n,min_size=19)
    elif kind=='feature':
        # Optional original/generated concept artwork is bound to the same named concept as its caption.
        items=spec['items'];require(2<=len(items)<=4,'feature needs 2–4 evidence points');asset=spec.get('asset');require(asset and spec.get('asset_aspect',0)>0,'feature requires asset and aspect')
        ar=spec['asset_aspect'];aw=min(540,360*ar);ah=aw/ar;x=40+(540-aw)/2;y=196+(360-ah)/2;s.image(x,y,aw,ah,asset,0);s.text(40,558,540,38,spec['asset_caption'],15,s.muted,True,'center',0)
        row=400/len(items)
        for i,it in enumerate(items):
            yy=198+i*row;a=PALETTE[i%len(PALETTE)];s.rect(630,yy+8,5,row-18,a,stage=i);s.text(651,yy+3,579,36,it['title'],23,s.ink,True,stage=i);s.text(651,yy+44,579,row-48,it['detail'],16,s.muted,stage=i)
    else:
        return compile_brief(spec)
    s.footer(spec['conclusion']);return s.elements,s.validate()

# Allowed structure counts and strict shape checks prevent overflowing entire slide.
def check_spec(s):
    kind=s['layout'];items=s.get('items',[])
    if kind in ('pipeline','trace','comparison','metric','orbit','timeline','layers','feature','formula'):
        require(isinstance(items,list) and 2<=len(items)<=6,'unsupported item count: split or redesign')
    if kind=='matrix':
        heads=s.get('headers',[]);rows=s.get('rows',[]);require(2<=len(heads)<=5 and 1<=len(rows)<=7 and all(len(r)==len(heads) for r in rows),'invalid/dense matrix')
    if kind=='ledger':
        g=s.get('groups',[]);require(2<=len(g)<=3 and all(1<=len(x.get('lines',[]))<=4 for x in g),'dense ledger')
    if kind=='chart':
        require(1<=len(s.get('values',[]))<=9 and len(set(s.get('categories',[])))==len(s.get('categories',[])),'invalid chart categories/count')

def check_elements(es):
    for e in es:
        if e['type']=='line':
            require(all(math.isfinite(e[k]) and 0<=e[k]<=maxv for k,maxv in [('x1',1280/96),('x2',1280/96),('y1',720/96),('y2',720/96)]),'line outside canvas')
        else:
            x,y,w,h=(e[k] for k in ('x','y','w','h'));require(all(math.isfinite(v) for v in (x,y,w,h)) and x>=0 and y>=0 and w>0 and h>0 and x+w<=1280/96+.001 and y+h<=720/96+.001,'object outside canvas')

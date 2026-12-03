"""Relation-preserving, composition-first native scene candidates.
The same evidence and copy survive variants; no aesthetic guarantee.
"""
from semantic_scene_v51 import Scene, INK, MUT, NAVY, TEAL, BLUE, GREEN, WHITE
from editorial_scene_v52 import compile_editorial,check_spec

# Each palette is coherent across slides. The default is restrained, not generic neon.
THEMES={
 'editorial':dict(bg='F6F5F1',ink='142C3A',muted='4F6670',accent='007A79',panel='E4ECE9',line='B3C8C2',dark='163E49',light='FDFCF9',on='FFFFFF'),
 'blueprint':dict(bg='EFF5FA',ink='102D48',muted='486477',accent='006C98',panel='DCEBF4',line='A5C4D5',dark='103A58',light='FFFFFF',on='FFFFFF'),
 'cinema':dict(bg='0B1E2F',ink='F5FAFD',muted='B7CFDC',accent='80E0E0',panel='16384B',line='4C7785',dark='1E4756',light='102B3D',on='FFFFFF'),
}
FAMILIES={'formula':('equation','stack','split'),'pipeline':('rail','stair','vertical'),'trace':('rail','stair','vertical'),'timeline':('rail','stair','vertical')}

def scene_for(spec,theme,variant):
    t=THEMES[theme];s=Scene(theme=='cinema');s.ink=t['ink'];s.muted=t['muted'];s.accent=t['accent'];items=spec.get('items',[]);n=len(items)
    if spec['layout'] not in FAMILIES:raise ValueError('no automatic variants for this relation; use custom art direction')
    if variant not in FAMILIES[spec['layout']]:raise ValueError('variant changes or does not support semantic relation')
    if not 2<=n<=4:raise ValueError('candidate needs 2–4 items; editorial split required')
    if not all(isinstance(x.get('title'),str) and x['title'].strip() and isinstance(x.get('detail'),str) and x['detail'].strip() for x in items):raise ValueError('incomplete item')
    # Full native slide, precise intentional alignment and contrast.
    s.rect(0,0,1280,720,t['bg']);s.rect(0,0,12,720,t['accent']);s.text(48,26,900,24,spec.get('kicker',''),12,t['accent'],True,min_size=12)
    s.text(48,58,1184,88,spec['title'],36,t['ink'],True,min_size=29);s.line(48,151,1232,151,t['line'],.9)
    def number(x,y,i,d=38):
        s.circle(x,y,d,t['accent'],stage=i);s.text(x,y+1,d,d-2,f'{i+1:02}',14,'0B1E2F' if theme=='cinema' else WHITE,True,'center',i,min_size=14)
    def content(x,y,w,it,i,h=88,ts=23,ds=16):
        s.text(x,y,w,42,it['title'],ts,t['ink'],True,stage=i,min_size=19)
        s.text(x,y+47,w,h,it['detail'],ds,t['muted'],stage=i,min_size=15)
    def output(x,y,w,h):
        s.rect(x,y,w,h,t['dark'],stage=n);s.text(x+20,y+5,w-40,h-10,spec['output'],25,t['on'],True,'center',n,min_size=20)
    if variant=='equation':
        gap=42;cw=(1184-gap*(n-1))/n
        for i,it in enumerate(items):
            x=48+i*(cw+gap);s.rect(x,201,cw,191,t['light'],t['line'],stage=i);s.rect(x,201,cw,5,t['accent'],stage=i);number(x+17,221,i);content(x+17,272,cw-34,it,i,61)
            if i<n-1:s.text(x+cw,282,gap,43,'+',27,t['accent'],True,'center',i,min_size=24)
            s.line(x+cw/2,392,x+cw/2,430,t['accent'],1.5,i)
        s.line(48+cw/2,430,1232-cw/2,430,t['accent'],1.5);s.line(640,430,640,463,t['accent'],1.5,arrow=True);output(228,467,824,100)
    elif variant in ('stack','split'):
        # Both express sum -> result. Stack uses vertical list; split uses an anchored result block.
        if variant=='stack':
            # Horizontal full-width strips, same term height: does not encode quantity.
            row=74 if n==4 else 91;start=192
            for i,it in enumerate(items):
                y=start+i*row;s.rect(89,y,1143,row-9,t['light'],stage=i);number(105,y+12,i,34)
                s.text(157,y+5,310,row-17,it['title'],24,t['ink'],True,stage=i,min_size=20)
                s.text(498,y+5,710,row-17,it['detail'],18,t['muted'],stage=i,min_size=15)
                if i>0:s.text(48,y+11,34,35,'+',20,t['accent'],True,'center',i,min_size=18)
            yy=start+n*row+8;output(48,yy,1184,72)
        else:
            row=94 if n==4 else 122;start=190
            for i,it in enumerate(items):
                y=start+i*row;number(55,y+11,i);s.line(110,y+row-12,702,y+row-12,t['line'],.9,i);content(110,y,575,it,i,44,24,17)
                if i<n-1:s.text(63,y+row-16,25,26,'+',16,t['accent'],True,'center',i,min_size=14)
                s.line(720,y+row/2,764,y+row/2,t['accent'],1.5,i)
            y1=start+row/2;y2=start+(n-.5)*row;s.line(764,y1,764,y2,t['accent'],1.5);s.line(764,(y1+y2)/2,802,(y1+y2)/2,t['accent'],1.5,arrow=True)
            s.rect(813,202,419,356,t['panel'])
            if spec.get('asset'):
                ar=spec['asset_aspect'];aw=min(375,184*ar);ah=aw/ar
                s.image(835+(375-aw)/2,217+(184-ah)/2,aw,ah,spec['asset'],n)
                s.text(835,404,375,39,spec['asset_caption'],12,t['muted'],True,'center',n,min_size=11)
                output(835,449,375,96)
            else:
                s.text(837,233,371,36,'Σ',18,t['accent'],True,min_size=18);output(835,302,375,130)
    else:
        # True sequence variants: order is unchanged and the only arrows represent progression.
        if variant=='rail':
            gap=28;cw=(1184-gap*(n-1))/n;cy=333;s.line(48+cw/2,cy,1232-cw/2,cy,t['line'],2.2)
            for i,it in enumerate(items):
                x=48+i*(cw+gap);cx=x+cw/2;number(cx-19,cy-19,i);s.text(x,213,cw,68,it['title'],24,t['ink'],True,'center',i,min_size=19)
                if it.get('period'):s.text(x,180,cw,27,it['period'],13,t['accent'],True,'center',i,min_size=12)
                s.line(cx,cy+23,cx,385,t['line'],1.3,i);s.text(x+9,402,cw-18,127,it['detail'],17,t['muted'],False,'center',i,min_size=15)
                if i<n-1:s.line(cx+26,cy,cx+cw+gap-26,cy,t['accent'],1.5,i,arrow=True)
        elif variant=='stair':
            gap=26;cw=(1184-gap*(n-1))/n
            for i,it in enumerate(items):
                x=48+i*(cw+gap);y=187+(n-1-i)*41;s.rect(x,y,cw,201,t['light'],t['line'],stage=i);s.rect(x,y,cw,5,t['accent'],stage=i);number(x+13,y+15,i)
                if it.get('period'):s.text(x+62,y+15,cw-72,37,it['period'],12,t['accent'],True,stage=i,min_size=12)
                content(x+14,y+65,cw-28,it,i,72,23,16)
                if i<n-1:s.line(x+cw+3,y+99,x+cw+gap-3,y+58,t['accent'],1.5,i,arrow=True)
        else:
            row=100 if n==4 else 132;start=176
            for i,it in enumerate(items):
                y=start+i*row;number(56,y+10,i,40)
                if i<n-1:s.line(76,y+53,76,y+row+4,t['accent'],1.4,i,arrow=True)
                s.text(127,y+1,340,row-(35 if it.get('period') else 15),it['title'],25,t['ink'],True,stage=i,min_size=19)
                s.line(490,y+3,490,y+row-14,t['line'],.9,i);s.text(521,y+4,705,row-17,it['detail'],18,t['muted'],stage=i,min_size=15)
                if it.get('period'):s.text(127,y+row-26,340,23,it['period'],12,t['accent'],True,stage=i,min_size=12)
    s.line(48,598,1232,598,t['line'],1.0);s.text(48,609,1184,53,spec['conclusion'],19,t['ink'],True,min_size=16)
    return s

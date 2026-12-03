"""Source-bound comparison and directed graph candidates; no inferred links or measurements."""
import math
from editorial_scene_v53 import FAMILIES as OLD, THEMES, scene_for as old_scene
from semantic_scene_v51 import Scene
from evidence_v52 import require
FAMILIES={**OLD,'comparison':('columns','paired-rows','decision-ledger'),'network':('ring','two-tier','stagger'),'hierarchy':('ring','two-tier','stagger'),'cycle':('ring','two-tier','stagger'),'feature':('art-left','art-right','art-center')}

def validate_graph(sp):
    ns=sp.get('items',[]); es=sp.get('edges',[]); ids=[n.get('id') for n in ns]
    require(3<=len(ns)<=5 and len(set(ids))==len(ids) and all(isinstance(x,str) and x for x in ids),'graph needs 3–5 uniquely named nodes')
    require(2<=len(es)<=5,'graph needs 2–5 explicit edges')
    require(all(x.get('title') and x.get('evidence_ids') and set(x['evidence_ids'])<=set(sp.get('evidence_ids',[])) for x in ns),'unbound node')
    eid=[e.get('id') for e in es];require(len(set(eid))==len(eid) and all(isinstance(x,str) and x for x in eid),'unique edge ids required')
    pairs=[]
    for e in es:
        require(e.get('from') in ids and e.get('to') in ids and e['from']!=e['to'] and type(e.get('directed')) is bool and e.get('label'),'invalid or unlabelled edge')
        require(e.get('evidence_ids') and set(e['evidence_ids'])<=set(sp.get('evidence_ids',[])),'unbound edge')
        pair=frozenset((e['from'],e['to']));require(pair not in pairs,'parallel or reciprocal pair unsupported; explicit custom scene required');pairs.append(pair)
    seen={ids[0]}
    for _ in ids:
        for e in es:
            if e['from'] in seen or e['to'] in seen:seen.update((e['from'],e['to']))
    require(len(seen)==len(ids),'disconnected graph requires separate design')
    if sp['layout']=='hierarchy':
        require(all(e['directed'] for e in es),'hierarchy requires directed parent-child edges')
        incoming={i:sum(e['to']==i for e in es) for i in ids};roots=[k for k,v in incoming.items() if v==0]
        require(len(roots)==1 and len(es)==len(ids)-1 and max(incoming.values())==1,'hierarchy must be a rooted tree')
        reached={roots[0]}
        for _ in ids:
            for e in es:
                if e['from'] in reached:reached.add(e['to'])
        require(len(reached)==len(ids),'hierarchy contains cycle/disconnected nodes')
    if sp['layout']=='cycle':
        require(len(es)==len(ids) and all(e['directed'] for e in es) and all(sum(e['from']==i for e in es)==sum(e['to']==i for e in es)==1 for i in ids),'cycle must be one directed closed loop')
    states=sp.get('states',[]);require(len(states)<=4,'maximum four scenario states')
    names=[]
    for st in states:
        require(isinstance(st.get('name'),str) and st['name'] and st.get('description') and st.get('evidence_ids') and set(st['evidence_ids'])<=set(sp['evidence_ids']),'unbound scenario')
        active=st.get('active_edges');require(isinstance(active,list) and len(set(active))==len(active) and set(active)<=set(eid),'unknown state edge');names.append(st['name'])
    require(len(set(names))==len(names),'duplicate state name')
    return ns,es

def header(sp,theme):
    t=THEMES[theme];s=Scene(theme=='cinema');s.ink=t['ink'];s.muted=t['muted'];s.accent=t['accent'];s.rect(0,0,1280,720,t['bg']);s.rect(0,0,12,720,t['accent']);s.text(48,26,1120,24,sp.get('kicker',''),12,t['accent'],True,min_size=12);s.text(48,58,1184,88,sp['title'],35,t['ink'],True,min_size=29);s.line(48,151,1232,151,t['line'],1);return s,t

def footer(s,t,sp):
    s.line(48,598,1232,598,t['line'],1);s.text(48,609,1184,53,sp['conclusion'],19,t['ink'],True,min_size=16)

def comparison(sp,theme,variant):
    items=sp['items'];n=len(items);require(2<=n<=4,'comparison requires 2–4 parallel items');require(all(x.get('title') and x.get('detail') and x.get('evidence_ids') and set(x['evidence_ids'])<=set(sp['evidence_ids']) for x in items),'comparison requires source-bound title/detail')
    s,t=header(sp,theme)
    if variant=='columns':
        cw=(1184-(n-1)*25)/n
        for i,it in enumerate(items):
            x=48+i*(cw+25);s.rect(x,195,cw,8,t['accent'],stage=i);s.text(x,218,cw,81,it['title'],27,t['ink'],True,'center',i,min_size=20);s.line(x,310,x+cw,310,t['line'],1,i);s.text(x+10,330,cw-20,205,it['detail'],20,t['muted'],False,'center',i,min_size=16)
    elif variant=='paired-rows':
        row=370/n
        for i,it in enumerate(items):
            y=193+i*row;s.rect(48,y,360,row-8,t['panel'],stage=i);s.text(64,y+8,328,row-24,it['title'],24,t['ink'],True,stage=i,min_size=18);s.text(438,y+4,780,row-16,it['detail'],20,t['muted'],stage=i,min_size=16);s.line(438,y+row-5,1232,y+row-5,t['line'],1,i)
    else:
        # Comparison options are parallel, not ranked or ordered. Equal cells encode no values.
        cols=2;rows=math.ceil(n/cols);cw=568;rh=380/rows
        for i,it in enumerate(items):
            x=48+(i%2)*616;y=185+(i//2)*rh;s.rect(x,y,cw,rh-12,t['light'],t['line'],stage=i);s.text(x+18,y+10,cw-36,55,it['title'],25,t['ink'],True,stage=i,min_size=20);s.text(x+18,y+72,cw-36,rh-88,it['detail'],18,t['muted'],stage=i,min_size=15)
    footer(s,t,sp);return s

def graph(sp,theme,variant):
    ns,es=validate_graph(sp);s,t=header(sp,theme);n=len(ns);w=184 if n==3 else 146;h=86 if n==3 else 72;cx=420;cy=375
    # Preserve actual hierarchy/root or cycle order, not accidental input list order.
    if sp['layout']=='hierarchy':
        byid={x['id']:x for x in ns};root=next(x['id'] for x in ns if not any(e['to']==x['id'] for e in es));ordered=[root]
        for k in ordered:ordered.extend(e['to'] for e in es if e['from']==k)
        ns=[byid[k] for k in ordered]
    elif sp['layout']=='cycle':
        byid={x['id']:x for x in ns};ordered=[ns[0]['id']]
        while len(ordered)<n:ordered.append(next(e['to'] for e in es if e['from']==ordered[-1]))
        ns=[byid[k] for k in ordered]
    if variant=='ring':
        pos=[(cx+247*math.cos(-math.pi/2+i*2*math.pi/n),cy+142*math.sin(-math.pi/2+i*2*math.pi/n)) for i in range(n)]
    elif variant=='two-tier':
        top=math.ceil(n/2);bot=n-top
        pos=[(140+(555*i/(top-1) if top>1 else 280),245) for i in range(top)]+[(140+(555*i/(bot-1) if bot>1 else 280),510) for i in range(bot)]
    else:
        pos=[(140+555*i/(n-1),250 if i%2==0 else 507) for i in range(n)]
    p={v['id']:pos[i] for i,v in enumerate(ns)}
    # Route straight segments only; reject graph layouts with lines penetrating an unrelated node.
    def endpoint(a,b):
        dx=b[0]-a[0];dy=b[1]-a[1];k=1/max(abs(dx)/(w/2+4),abs(dy)/(h/2+4));return (a[0]+dx*k,a[1]+dy*k)
    def crosses(a,b,c):
        # Slab intersection (including boundary), no guessed connector routing.
        lo,hi=0.,1.
        for k,r in ((0,w/2+3),(1,h/2+3)):
            d=b[k]-a[k];mn=c[k]-r;mx=c[k]+r
            if abs(d)<1e-9:
                if not mn<=a[k]<=mx:return False
            else:
                aa,bb=sorted(((mn-a[k])/d,(mx-a[k])/d));lo=max(lo,aa);hi=min(hi,bb)
                if lo>hi:return False
        return True
    for i,e in enumerate(es):
        a,b=p[e['from']],p[e['to']];a1=endpoint(a,b);b1=endpoint(b,a)
        if any(crosses(a1,b1,q) for k,q in p.items() if k not in (e['from'],e['to'])):s.fit_flags.append({'edge':e['id'],'reason':'line intersects unrelated node; redesign'})
        start=len(s.elements);s.line(*a1,*b1,t['accent'],1.8,i,arrow=e['directed']);
        for j,el in enumerate(s.elements[start:]):el['edgeId']=e['id'];el['edgeMain']=j==0
    # Edge identifiers are attached to the line; check conflicts with other nodes and labels.
    labels=[]
    for i,e in enumerate(es):
        a,b=p[e['from']],p[e['to']];mx,my=(a[0]+b[0])/2,(a[1]+b[1])/2
        # candidate alternate label positions along the line; use collision check.
        chosen=None
        for f in (.5,.35,.65,.25,.75):
            q=(a[0]+(b[0]-a[0])*f,a[1]+(b[1]-a[1])*f)
            if all(abs(q[0]-c[0])>w/2+18 or abs(q[1]-c[1])>h/2+18 for c in pos) and all(math.hypot(q[0]-z[0],q[1]-z[1])>36 for z in labels):chosen=q;break
        if chosen is None:s.fit_flags.append({'edge':e['id'],'reason':'edge label collision; redesign'});chosen=(mx,my)
        labels.append(chosen);x,y=chosen;start=len(s.elements);s.circle(x-14,y-14,28,t['dark'],stage=i);s.text(x-14,y-13,28,26,str(i+1),11,t['on'],True,'center',i,min_size=11)
        for el in s.elements[start:]:el['edgeId']=e['id']
    for i,it in enumerate(ns):
        x,y=pos[i];s.rect(x-w/2,y-h/2,w,h,t['light'],t['accent'],r=.05);s.rect(x-w/2,y-h/2,w,5,t['accent']);s.text(x-w/2+8,y-h/2+9,w-16,h-15,it['title'],21 if n==3 else 18,t['ink'],True,'center',min_size=15)
    s.line(824,185,824,573,t['line'],1);s.text(850,179,382,29,'CONNECTIONS',12,t['accent'],True,min_size=12)
    row=350/len(es)
    for i,e in enumerate(es):
        yy=213+i*row;start=len(s.elements);s.circle(850,yy+5,27,t['dark'],stage=i);s.text(850,yy+5,27,27,str(i+1),11,t['on'],True,'center',i,min_size=11);s.text(892,yy,335,row-8,e['label'],17,t['ink'],True,stage=i,min_size=14)
        for el in s.elements[start:]:el['edgeId']=e['id']
    # Node descriptions, if needed, are in notes and source manifest, not silently represented as labels.
    footer(s,t,sp);return s

def feature(sp,theme,variant):
    items=sp['items'];n=len(items);require(2<=n<=4,'feature needs 2–4 independently anchored labels');require(sp.get('asset') and sp.get('asset_caption') and sp.get('asset_aspect',0)>0,'actual image / ratio / caption required')
    for it in items:
        a=it.get('anchor');require(it.get('title') and it.get('detail') and it.get('evidence_ids') and set(it['evidence_ids'])<=set(sp['evidence_ids']) and isinstance(a,list) and len(a)==2 and all(type(v) in (float,int) and .06<=v<=.94 for v in a),'source bound item and reviewed normalized image anchor required')
    require(all(math.dist(a['anchor'],b['anchor'])>=.12 for i,a in enumerate(items) for b in items[:i]),'image anchors overlap; redesign')
    s,t=header(sp,theme);ar=sp['asset_aspect'];box=(48,168,565,394) if variant=='art-left' else (667,168,565,394) if variant=='art-right' else (385,168,510,394)
    x,y,w,h=box;aw=min(w,h*ar);ah=aw/ar;ix=x+(w-aw)/2;iy=y+(h-ah)/2
    s.image(ix,iy,aw,ah,sp['asset']);s.text(x,iy+ah+6,w,26,sp['asset_caption'],12,t['muted'],True,'center',min_size=11)
    for i,it in enumerate(items):
        ax,ay=it['anchor'];px=ix+ax*aw;py=iy+ay*ah
        if variant in ('art-left','art-right'):
            rank=sorted(range(n),key=lambda j:items[j]['anchor'][1]).index(i);ty0=185+rank*390/n;right=variant=='art-left';boundary=ix+aw if right else ix;end=650 if right else 630;mid=(boundary+end)/2;sgn=1 if right else -1
            s.line(px+sgn*16,py,boundary,py,t['accent'],1.1,i);s.line(boundary,py,mid,py,t['accent'],1.1,i);s.line(mid,py,end,ty0+20,t['accent'],1.1,i)
        s.circle(px-16,py-16,32,t['dark'],t['on'],stage=i);s.text(px-16,py-15,32,30,str(i+1),13,t['on'],True,'center',i,min_size=13)
        if variant=='art-center':
            side=i%2;row=i//2;tx=48 if side==0 else 925;tw=306;ty=220+row*173;rh=154
        else:
            tx=660 if variant=='art-left' else 48;tw=572;rh=390/n;ty=185+rank*rh
        s.rect(tx,ty+5,4,rh-12,t['accent'],stage=i);s.circle(tx+16,ty+7,28,t['dark'],stage=i);s.text(tx+16,ty+7,28,28,str(i+1),12,t['on'],True,'center',i,min_size=12)
        s.text(tx+55,ty+1,tw-64,43,it['title'],23,t['ink'],True,stage=i,min_size=18);s.text(tx+55,ty+47,tw-64,rh-52,it['detail'],16,t['muted'],stage=i,min_size=14)
    footer(s,t,sp);return s

def scene_for(sp,theme,variant):
    require(sp.get('layout') in FAMILIES and variant in FAMILIES[sp['layout']],'unsupported layout/variant')
    if sp['layout'] in OLD:return old_scene(sp,theme,variant)
    if sp['layout']=='comparison':return comparison(sp,theme,variant)
    if sp['layout']=='feature':return feature(sp,theme,variant)
    return graph(sp,theme,variant)

"""Source-preserving coordinate matrices. Explicit region labels only; no inferred risk tiers.
Crowded points use an indexed ledger, exact coordinates, and distinct callouts.
"""
import math
from collections import OrderedDict

def require(ok,message):
 if not ok: raise ValueError(message)

def numeric(v): return type(v) in (int,float) and math.isfinite(v)
def fmt(v): return str(v) if isinstance(v,int) else repr(v)

def plan(p):
 b=p.get('bounds');require(isinstance(b,list) and len(b)==4 and all(numeric(x) for x in b) and b[0]<b[1] and b[2]<b[3],'invalid matrix bounds');a,z,c,d=b;require(math.isfinite(z-a) and math.isfinite(d-c),'matrix span overflow')
 t=p.get('thresholds',[a/2+z/2,c/2+d/2]);require(isinstance(t,list) and len(t)==2 and all(numeric(v) for v in t) and a<t[0]<z and c<t[1]<d,'invalid matrix thresholds')
 points=p.get('points');require(isinstance(points,list) and 1<=len(points)<=12,'matrix points 1..12')
 regions=p.get('regions',[]);require(isinstance(regions,list) and len(regions) in (0,4),'supply all four explicit region definitions or none');by={}
 require(not regions or 'thresholds' in p,'explicit thresholds required for semantic regions')
 for r in regions:
  require(isinstance(r,dict) and r.get('quadrant') in ('upper_left','upper_right','lower_left','lower_right') and r['quadrant'] not in by,'invalid or duplicate region');require(isinstance(r.get('label'),str) and r['label'].strip() and len(r['label'])<=35,'region label required (max 35 chars)');require(r.get('tone') in ('neutral','positive','caution','critical'),'explicit region tone required');require(isinstance(r.get('source_ids'),list) and r['source_ids'] and set(r['source_ids'])<=set(p['source_ids']),'region must be source bound');by[r['quadrant']]=r
 groups=OrderedDict();ledger=[]
 for n,v in enumerate(points,1):
  require(isinstance(v,dict) and numeric(v.get('x')) and numeric(v.get('y')) and a<=v['x']<=z and c<=v['y']<=d,'point outside bounds');require(isinstance(v.get('label'),str) and v['label'].strip(),'point label required');require(isinstance(v.get('source_ids'),list) and v['source_ids'] and set(v['source_ids'])<=set(p['source_ids']),'point must be source bound');k=(v['x'],v['y']);groups.setdefault(k,[]).append(n);ledger.append({'number':n,'label':v['label'],'x':v['x'],'y':v['y'],'source_ids':v['source_ids']})
 # Distinct numeric points remain distinct; identical coordinates share one marker.
 markers=[{'x':k[0],'y':k[1],'numbers':v,'source_ids':list(dict.fromkeys(s for n in v for s in ledger[n-1]['source_ids']))} for k,v in groups.items()]
 return {'bounds':b,'thresholds':t,'regions':by,'ledger':ledger,'markers':markers,'explicit_thresholds':'thresholds' in p}

def clusters(markers,plot,bounds,min_px=14):
 """Group visually indistinguishable points only for the callout display.
 Never aggregate or move a numeric point. The exact point ledger is unchanged.
 """
 x,y,w,h=plot;a,b,c,d=bounds
 xy=[(x+(m['x']-a)/(b-a)*w,y+h-(m['y']-c)/(d-c)*h) for m in markers]
 parent=list(range(len(markers)))
 def root(i):
  while parent[i]!=i:i=parent[i]
  return i
 for i,(px,py) in enumerate(xy):
  for j,(qx,qy) in enumerate(xy[:i]):
   if math.hypot(px-qx,py-qy)<min_px:parent[root(i)]=root(j)
 groups=OrderedDict()
 for i,m in enumerate(markers):groups.setdefault(root(i),[]).append(m)
 return [{'x':g[0]['x'],'y':g[0]['y'],'numbers':[n for m in g for n in m['numbers']],'source_ids':list(dict.fromkeys(z for m in g for z in m['source_ids'])),'coordinates':[{'x':m['x'],'y':m['y'],'numbers':m['numbers']} for m in g]} for g in groups.values()]

def callouts(markers,plot,bounds):
 """Bounded placement of numbered tags. If no safe location exists, block rather than hide data."""
 x,y,w,h=plot;a,b,c,d=bounds
 anchors=[(x+(m['x']-a)/(b-a)*w,y+h-(m['y']-c)/(d-c)*h) for m in markers];occupied=[];out=[];segments=[]
 from apex59_layout import hits_rect
 def overlap(u,v):return min(u[0]+u[2],v[0]+v[2])>max(u[0],v[0]) and min(u[1]+u[3],v[1]+v[3])>max(u[1],v[1])
 # Use one short ID per unique coordinate, ledger records group membership.
 for i,(px,py) in enumerate(anchors,1):
  candidates=[]
  for rad in (24,43,65,90,120,155,190,230,280,330,390,470):
   for j in range(16):
    ang=j*math.tau/16;X=px+rad*math.cos(ang)-15;Y=py+rad*math.sin(ang)-12;box=[X,Y,30,24]
    if X<x or Y<y or X+30>x+w or Y+24>y+h:continue
    if any(overlap(box,q) for q in occupied):continue
    end=(X+15,Y+12)
    if any(hits_rect((px,py),end,q) for q in occupied) or any(hits_rect(A,B,box) for A,B in segments):continue
    if any(overlap(box,[A-6,B-6,12,12]) for A,B in anchors):continue
    candidates.append((rad,j,box))
   if candidates:break
  require(bool(candidates),'matrix callouts too dense; split slide or supply separate detail page')
  box=min(candidates,key=lambda q:(q[0],q[1]))[2];occupied.append(box);segments.append(((px,py),(box[0]+15,box[1]+12)));out.append({'group':i,'anchor':[px,py],'box':box,'numbers':markers[i-1]['numbers']})
 return out

def render(builder):
 p=builder.p;r=plan(p);a,b,c,d=r['bounds'];tx,ty=r['thresholds'];x,y,w,h=180,228,620,366;xx=(tx-a)/(b-a)*w;yy=(d-ty)/(d-c)*h
 colors={'neutral':'#F3F6F8','positive':'#EAF4F1','caution':'#F8EEDC','critical':'#F8E3E1'}
 quadrants={'upper_left':[x,y,xx,yy],'upper_right':[x+xx,y,w-xx,yy],'lower_left':[x,y+yy,xx,h-yy],'lower_right':[x+xx,y+yy,w-xx,h-yy]}
 for name,box in quadrants.items():
  region=r['regions'].get(name);builder.add('rect','composition',box,fill=colors[region['tone']] if region else '#F3F6F8',stroke='#CAD9E0')
 builder.text([x,190,w,32],p['x_label']+' ('+fmt(a)+' ~ '+fmt(b)+')',14,align='center');builder.text([80,345,92,115],p['y_label']+'\n'+fmt(c)+' ~ '+fmt(d),13,align='center');builder.text([x,610,250,35],'구분 기준' if r['explicit_thresholds'] else '좌표 중간값',12,align='right',color='#5D7788');builder.text([x+265,610,125,35],fmt(tx),12,align='center');builder.text([x+415,610,125,35],fmt(ty),12,align='center')
 # No domain-specific classification inferred by pattern name. All labels and tones source supplied.
 builder.text([830,186,365,33],'항목별 실제 좌표',16,bold=True)
 display=clusters(r['markers'],[x,y,w,h],r['bounds']);r['display_clusters']=display
 rowh=30 if len(r['ledger'])<=10 else 28;Y=228;gmap={n:i for i,m in enumerate(display,1) for n in m['numbers']}
 for v in r['ledger']:
  group=gmap[v['number']];builder.text([830,Y,362,rowh-2],f'{group:02d}  {v["label"]}  ({fmt(v["x"])}, {fmt(v["y"])})',12,source_ids=v['source_ids']);builder.line(830,Y+rowh-1,1192,Y+rowh-1,'#CAD9E0',.5);Y+=rowh
 if r['regions']:
  # Explicit region labels are shown outside plot to avoid covering points.
  y2=max(552,Y+6);require(y2+4*22<=650,'region ledger too dense; split slide')
  for i,(name,region) in enumerate(r['regions'].items()):
   loc={'upper_left':'좌상','upper_right':'우상','lower_left':'좌하','lower_right':'우하'}[name];builder.add('rect','composition',[830,y2+i*22,13,13],fill=colors[region['tone']],stroke='#CAD9E0');builder.text([852,y2+i*22-3,341,20],loc+'  '+region['label'],11,source_ids=region['source_ids'])
 tags=callouts(display,[x,y,w,h],r['bounds'])
 if any(len(m['numbers'])>1 for m in display):builder.text([830,156,365,29],'같거나 가까운 좌표는 번호를 공유',11,color='#5D7788')
 for c0 in tags:
  px,py=c0['anchor'];bx,by,bw,bh=c0['box'];builder.line(px,py,bx+bw/2,by+bh/2,'#5D7788',.8)
 for m in r['markers']:
  px=x+(m['x']-a)/(b-a)*w;py=y+h-(m['y']-c)/(d-c)*h;builder.add('ellipse','semantic',[px-4,py-4,8,8],fill='#167E8B',source_ids=m['source_ids'])
 for c0 in tags:
  m=display[c0['group']-1];builder.node(c0['box'],str(c0['group']).zfill(2),m['source_ids'],'#14374D',color='#FFFFFF',size=11,bold=True)
 builder.s['matrix_evidence']=r

"""Bounded constraint search for levelled reference graphs; no changes to source topology.
Optimizes crossings, node avoidance and line lengths, not free-form artistic certification.
"""
from itertools import permutations,product
from math import hypot,isfinite

def req(v,msg):
 if not v:raise ValueError(msg)

def ports(a,b):
 x,y,w,h=a;X,Y,W,H=b;dx=X+W/2-x-w/2;dy=Y+H/2-y-h/2
 return (3,1) if abs(dx)>=abs(dy) and dx>0 else (1,3) if abs(dx)>=abs(dy) else (2,0) if dy>0 else (0,2)
def port(b,i):
 x,y,w,h=b;return [(x+w/2,y),(x,y+h/2),(x+w/2,y+h),(x+w,y+h/2)][i]
def cross(a,b,c,d):
 def orient(p,q,r):return (q[0]-p[0])*(r[1]-p[1])-(q[1]-p[1])*(r[0]-p[0])
 return orient(a,b,c)*orient(a,b,d)<-1e-6 and orient(c,d,a)*orient(c,d,b)<-1e-6

def hits_rect(a,b,r):
 x,y,w,h=r;corners=[(x+2,y+2),(x+w-2,y+2),(x+w-2,y+h-2),(x+2,y+h-2)]
 inside=lambda p:x+2<p[0]<x+w-2 and y+2<p[1]<y+h-2
 return inside(a) or inside(b) or any(cross(a,b,u,v) for u,v in zip(corners,corners[1:]+corners[:1]))
def score(boxes,edges):
 segments=[];obstructions=0;length=0;crossings=0
 for e in edges:
  u,v=e['from'],e['to'];p,q=ports(boxes[u],boxes[v]);a,b=port(boxes[u],p),port(boxes[v],q);length+=hypot(b[0]-a[0],b[1]-a[1]);obstructions+=sum(hits_rect(a,b,r) for k,r in boxes.items() if k not in (u,v));segments.append((u,v,a,b))
 for i,(u,v,a,b) in enumerate(segments):
  for U,V,A,B in segments[i+1:]:
   if len({u,v,U,V})==4 and cross(a,b,A,B):crossings+=1
 return (obstructions,crossings,round(length,3))

def layout(groups,edges,prefer='auto',limit=2048):
 levels=sorted(groups);req(levels==list(range(len(levels))) and 1<=len(levels)<=5,'invalid levels');ids=[x['id'] for g in groups.values() for x in g];req(len(ids)==len(set(ids)) and len(ids)<=12 and all(1<=len(g)<=4 for g in groups.values()),'invalid node inventory');req(all(e['from'] in ids and e['to'] in ids and e['from']!=e['to'] for e in edges),'invalid edge')
 def boxes(order,orientation):
  result={}
  for k,g in zip(levels,order):
   n=len(g)
   if orientation=='vertical':
    h=min(86,390/max(1,len(levels))-12);y=205+(400-h)*k/max(1,len(levels)-1);w=min(248,(1080-24*(n-1))/n);x=640-(n*w+(n-1)*24)/2
    for j,key in enumerate(g):result[key]=[x+j*(w+24),y,w,h]
   else:
    w=min(220,1080/max(1,len(levels))-20);x=95+(1090-w)*k/max(1,len(levels)-1);h=min(80,(390-20*(n-1))/n);y=405-(n*h+(n-1)*20)/2
    for j,key in enumerate(g):result[key]=[x,y+j*(h+20),w,h]
  return result
 orders=[tuple(x['id'] for x in groups[k]) for k in levels];orientations=['vertical','horizontal'] if prefer=='auto' else [prefer];req(all(x in ('vertical','horizontal') for x in orientations),'invalid orientation');best=None;count=0;baseline=score(boxes(orders,orientations[0]),edges)
 # Always evaluate both baseline orientations, then bounded deterministic variants.
 def consider(order,o):
  nonlocal best,count
  b=boxes(order,o);s=score(b,edges);count+=1
  if best is None or s<best[0]:best=(s,b,o)
 for o in orientations:consider(orders,o)
 for order in product(*(list(permutations(g)) for g in orders)):
  if count>=limit:break
  for o in orientations:consider(order,o)
 return {'boxes':best[1],'orientation':best[2],'score':list(best[0]),'baseline':list(baseline),'candidates':count,'bounded_search':True}

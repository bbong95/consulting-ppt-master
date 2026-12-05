"""Shared deterministic chart geometry, native/vector editability contract.
Data is explicit, not inferred. Custom charts return editable marks for both backends.
Coordinates are normalized to chart box (0..1). No misleading 3D or fabricated data.
"""
from __future__ import annotations
import math
from collections import Counter

PALETTE=['#167E8B','#436EAA','#D19548','#9A657D','#698E63','#725FA3']
TYPES={'bar','column','stacked_bar','stacked_column','line','area','scatter','pie','doughnut','radar','waterfall','dumbbell','lollipop','bullet','heatmap','slope','bump','treemap','gantt','sankey'}
NATIVE={'bar','column','stacked_bar','stacked_column','line','area','scatter','pie','doughnut','radar'}
def num(x):return type(x) in (int,float) and math.isfinite(x)
def require(c,m):
 if not c:raise ValueError(m)
def label(x):return str(int(x)) if float(x).is_integer() else ('%.6g'%x)
def validate(c):
 t=c.get('type');require(t in TYPES,'unknown chart type');require(isinstance(c.get('unit'),str),'explicit unit required');require(isinstance(c.get('source_ids'),list) and c['source_ids'],'source_ids required')
 if t=='sankey':
  nodes=c.get('nodes',[]);edges=c.get('edges',[]);ids=[n['id'] for n in nodes];require(len(ids)>=2 and len(set(ids))==len(ids),'invalid nodes');require(all(n.get('label') and type(n.get('stage')) is int and n['stage']>=0 for n in nodes),'explicit stage and label required');m={n['id']:n for n in nodes}
  require(edges and all(e['source'] in m and e['target'] in m and m[e['source']]['stage']<m[e['target']]['stage'] and num(e['value']) and e['value']>0 for e in edges),'invalid Sankey flow or nonpositive value');return c
 if t=='gantt':
  rows=c.get('tasks',[]);require(rows and all(r.get('label') and num(r.get('start')) and num(r.get('end')) and r['end']>=r['start'] for r in rows),'invalid tasks');return c
 if t=='scatter':
  ss=c.get('series',[]);require(ss and all(s.get('name') and s.get('points') and all(isinstance(v,list) and len(v)==2 and all(num(x) for x in v) for v in s['points']) for s in ss),'scatter requires XY points');return c
 cats=c.get('categories',[]);ss=c.get('series',[]);require(0<len(cats)<=100 and all(isinstance(x,str) and x.strip() for x in cats) and len(set(cats))==len(cats),'unique category names required');require(0<len(ss)<=20 and all(s.get('name') and len(s.get('values',[]))==len(cats) and all(x is None or num(x) for x in s['values']) for s in ss),'series size or values invalid')
 if t not in ('line','area','heatmap'):require(all(v is not None for s in ss for v in s['values']),'missing values unsupported for this type; do not substitute zero')
 if t in ('pie','doughnut','treemap'):require(len(ss)==1 and all(v>=0 for v in ss[0]['values']) and sum(ss[0]['values'])>0,'composition requires nonnegative values and nonzero total')
 if t in ('dumbbell','slope','bullet'):require(len(ss)==2,'two series required')
 if t in ('waterfall','lollipop','treemap'):require(len(ss)==1,'one series required')
 if t=='bump':require(len(cats)>=2 and all(all(1<=v<=20 and v==int(v) for v in s['values']) for s in ss),'rank integers required')
 if t=='radar':require(len(cats)>=3 and all(v>=0 for s in ss for v in s['values']),'nonnegative radar axes required')
 if t=='waterfall':require(c.get('waterfall_start_is_total') is True,'explicit waterfall opening total required')
 if t in ('stacked_bar','stacked_column'):require(all(v>=0 for s in ss for v in s['values']),'negative stacked data requires explicit separate implementation')
 if t=='bullet':require(all(v>=0 for s in ss for v in s['values']),'bullet nonnegative data required')
 return c

def luminance(color):
 rgb=[int(color[i:i+2],16)/255 for i in (1,3,5)]
 return sum((v/12.92 if v<=.04045 else ((v+.055)/1.055)**2.4)*k for v,k in zip(rgb,(.2126,.7152,.0722)))
def contrast(a,b):
 x,y=sorted((luminance(a),luminance(b)));return (y+.05)/(x+.05)
def label_color(background):
 return max(('#FFFFFF','#000000'),key=lambda c:contrast(c,background))
def compile(c):
 validate(c);t=c['type'];m=[];cats=c.get('categories',[]);ss=c.get('series',[]);u=c['unit'];N=len(cats)
 def rect(x,y,w,h,fill,stroke=None):
  if w>0 and h>0:m.append(dict(type='rect',x=x,y=y,w=w,h=h,fill=fill,stroke=stroke))
 def line(x,y,X,Y,color='#8293A3',width=1.3):m.append(dict(type='line',x1=x,y1=y,x2=X,y2=Y,color=color,width=width))
 def text(x,y,w,h,s,align='left',size=13,color='#253B4B',bold=False):m.append(dict(type='text',x=x,y=y,w=w,h=h,text=str(s),align=align,size=size,color=color,bold=bold))
 def circle(x,y,r,color):m.append(dict(type='ellipse',x=x-r,y=y-r,w=2*r,h=2*r,fill=color))
 def poly(points,fill,stroke=None):m.append(dict(type='polygon',points=points,fill=fill,stroke=stroke))
 def col(i):return PALETTE[i%len(PALETTE)]
 def legend():
  if len(ss)>1:
   for i,s in enumerate(ss):x=.18+(i%4)*.20;y=.005+(i//4)*.035;rect(x,y+.007,.015,.016,col(i));text(x+.022,y,.17,.035,s['name'],size=10)
 def horizontal_range(values):
  a=min(0,min(values));b=max(0,max(values));return (a,b if b>a else a+1)
 def xmap(v,a,b):return .22+(v-a)/(b-a)*.70
 def ymap(v,a,b):return .78-(v-a)/(b-a)*.62
 def axes(a,b,horizontal):
  for i in range(5):
   v=a+(b-a)*i/4
   if horizontal:x=xmap(v,a,b);line(x,.09,x,.87,'#D0DCE2',.65);text(x-.046,.885,.092,.055,label(v),'center',10)
   else:y=ymap(v,a,b);line(.15,y,.94,y,'#D0DCE2',.65);text(.005,y-.025,.135,.05,label(v),'right',10)
  if horizontal:line(xmap(0,a,b),.09,xmap(0,a,b),.87,'#728795')
  else:line(.15,ymap(0,a,b),.94,ymap(0,a,b),'#728795')
  text(.01,.94,.98,.05,u,size=10)
 def cat_y(i):return .12+(i+.5)*.73/max(1,N)
 def cat_x(i):return .17+(i+.5)*.75/max(1,N)
 def cat_labels(horizontal):
  for i,k in enumerate(cats):
   if horizontal:text(.005,cat_y(i)-.036,.20,.072,k,'right',11)
   else:text(cat_x(i)-.36/max(1,N),.80,.72/max(1,N),.115,k,'center',10)
 if t in ('bar','column','stacked_bar','stacked_column','line','area','lollipop','waterfall','dumbbell','bullet','slope','bump'):
  values=[v for s in ss for v in s['values'] if v is not None];require(values,'no numeric data');horizontal=t in ('bar','stacked_bar','lollipop','dumbbell','bullet');vals=values[:]
  if t.startswith('stacked'):vals=[sum(s['values'][i] for s in ss) for i in range(N)]
  if t=='waterfall':
   total=0;vals=[0];pairs=[]
   for i,v in enumerate(values):
    before=0 if i==0 else total;total=before+v;pairs.append((before,total));vals.extend((before,total))
  a,b=horizontal_range(vals)
  if 'shared_domain' in c:
   d=c['shared_domain'];require(t in ('bar','column','line') and isinstance(d,list) and len(d)==2 and all(num(x) for x in d) and d[0]<=min(0,min(vals)) and d[1]>=max(0,max(vals)) and d[1]>d[0],'invalid shared domain');a,b=d
  if t=='bump':a,b=1,max(values);b=max(b,a+1)
  # rank charts are deliberately non-zero-based, smaller ranks plotted above larger ranks.
  def Y(v):return .16+(v-a)/(b-a)*.62 if t=='bump' else ymap(v,a,b)
  if t=='bump':
   for v in range(1,int(b)+1):y=Y(v);line(.15,y,.94,y,'#D0DCE2',.6);text(.01,y-.02,.12,.04,v,'right',10)
   text(.01,.94,.98,.05,u,size=10)
  else:axes(a,b,horizontal)
  cat_labels(horizontal);legend()
  if t in ('bar','column','stacked_bar','stacked_column'):
   stacked=t.startswith('stacked');n=len(ss)
   for i in range(N):
    cumulative=0
    for j,s in enumerate(ss):
     v=s['values'][i];lo=cumulative if stacked else 0;hi=lo+v; cumulative=hi if stacked else cumulative
     if horizontal:
      h=.52/max(1,N)/(1 if stacked else n);y=cat_y(i)-.26/max(1,N)+(0 if stacked else j*h);x1,x2=xmap(lo,a,b),xmap(hi,a,b);rect(min(x1,x2),y,abs(x2-x1),h*.9,col(j));text(min(.92,max(.22,x2)),y,.075,h*.9,label(v),'left',10)
     else:
      w=.55/max(1,N)/(1 if stacked else n);x=cat_x(i)-.275/max(1,N)+(0 if stacked else j*w);y1,y2=Y(lo),Y(hi);rect(x,min(y1,y2),w*.9,abs(y2-y1),col(j));text(x,max(.065,min(y1,y2)-.045),w,.04,label(v),'center',10)
  elif t=='waterfall':
   for i,(lo,hi) in enumerate(pairs):
    x=cat_x(i);w=.53/max(1,N);rect(x-w/2,min(Y(lo),Y(hi)),w,abs(Y(lo)-Y(hi)),col(0) if i==0 or hi>=lo else '#BA6B60');text(x-w/2,max(.07,min(Y(lo),Y(hi))-.05),w,.045,label(values[i]),'center',10)
    if i+1<N:line(x+w/2,Y(hi),cat_x(i+1)-w/2,Y(hi),'#9BAAB4',1)
   text(.62,.01,.36,.055,'합계 '+label(pairs[-1][1])+((' '+u) if u else ''),'right',12,bold=True)
  elif t in ('line','area','slope','bump'):
   for j,s in enumerate(ss):
    prev=None;run=[]
    for i,v in enumerate(s['values']):
     if v is None:
      if t=='area' and len(run)>=2:poly([(run[0][0],Y(0)),*run,(run[-1][0],Y(0))],col(j))
      prev=None;run=[];continue
     p=(cat_x(i),Y(v));run.append(p)
     if prev:line(*prev,*p,col(j),2)
     circle(*p,.007,col(j));text(p[0]-.045,max(.065,p[1]-.044),.09,.036,label(v),'center',10,'#253B4B');prev=p
    if t=='area' and len(run)>=2:poly([(run[0][0],Y(0)),*run,(run[-1][0],Y(0))],col(j))
   if t=='area':m.sort(key=lambda x:0 if x['type']=='polygon' else 1)
  elif t in ('lollipop','dumbbell','bullet'):
   for i in range(N):
    y=cat_y(i);v=ss[0]['values'][i];x=xmap(v,a,b)
    if t=='lollipop':line(xmap(0,a,b),y,x,y,col(0),2);circle(x,y,.012,col(0));text(min(x+.012,.93),y-.025,.07,.05,label(v),size=10)
    else:
     w=ss[1]['values'][i];X=xmap(w,a,b)
     if t=='dumbbell':line(x,y,X,y,'#9FAFB9',2);circle(x,y,.012,col(0));circle(X,y,.012,col(1));text(min(x,X)-.04,y-.055,.08,.04,label(min(v,w)),'center',10);text(max(x,X)-.04,y+.018,.08,.04,label(max(v,w)),'center',10)
     else:rect(xmap(0,a,b),y-.024,max(0,xmap(b,a,b)-xmap(0,a,b)),.048,'#DCE5E9');rect(xmap(0,a,b),y-.014,max(0,x-xmap(0,a,b)),.028,col(0));line(X,y-.038,X,y+.038,col(1),3);text(min(x+.008,.93),y-.022,.07,.044,label(v),size=10)
 elif t=='scatter':
  allp=[p for s in ss for p in s['points']];xs=[p[0] for p in allp];ys=[p[1] for p in allp];a,b=min(xs),max(xs);d,e=min(ys),max(ys);b=b if b>a else a+1;e=e if e>d else d+1
  for k in range(5):x=.14+.78*k/4;y=.82-.66*k/4;line(x,.16,x,.82,'#D0DCE2',.6);line(.14,y,.92,y,'#D0DCE2',.6);text(x-.04,.84,.08,.06,label(a+(b-a)*k/4),'center',10);text(.005,y-.025,.125,.05,label(d+(e-d)*k/4),'right',10)
  for j,s in enumerate(ss):
   for x,y in s['points']:circle(.14+.78*(x-a)/(b-a),.82-.66*(y-d)/(e-d),.009,col(j))
  legend();text(.01,.94,.98,.05,u,size=10)
 elif t in ('pie','doughnut'):
  values=ss[0]['values'];total=sum(values);a=-math.pi/2;inner=.14 if t=='doughnut' else 0;outer=.32;cx,cy=.38,.50
  for i,v in enumerate(values):
   if not v:continue
   b=a+2*math.pi*v/total;steps=max(3,math.ceil((b-a)*18));arc=[(cx+outer*math.cos(a+(b-a)*k/steps),cy+outer*math.sin(a+(b-a)*k/steps)) for k in range(steps+1)];inside=[(cx+inner*math.cos(a+(b-a)*k/steps),cy+inner*math.sin(a+(b-a)*k/steps)) for k in reversed(range(steps+1))] if inner else [(cx,cy)];poly(arc+inside,col(i),'#FFFFFF');a=b
  for i,v in enumerate(values):y=.12+i*.74/max(1,N);rect(.76,y,.025,.026,col(i));text(.795,y-.012,.20,.05,cats[i]+' '+label(v)+' '+u,size=10)
 elif t=='radar':
  vmax=max(v for s in ss for v in s['values']) or 1;cx,cy=.50,.52;R=.31
  def point(i,v):a=-math.pi/2+2*math.pi*i/N;return (cx+R*v*math.cos(a),cy+R*v*math.sin(a))
  for k in range(1,5):
   p=[point(i,k/4) for i in range(N)]
   for a,b in zip(p,p[1:]+p[:1]):line(*a,*b,'#D0DCE2',.8)
  for i,k in enumerate(cats):p=point(i,1);line(cx,cy,*p,'#D0DCE2',.7);q=point(i,1.2);text(q[0]-.075,q[1]-.025,.15,.05,k,'center',10)
  for j,s in enumerate(ss):
   p=[point(i,v/vmax) for i,v in enumerate(s['values'])]
   for a,b in zip(p,p[1:]+p[:1]):line(*a,*b,col(j),2)
   for a in p:circle(*a,.009,col(j))
  legend();text(.01,.94,.98,.05,u,size=10)
 elif t=='heatmap':
  vals=[v for s in ss for v in s['values'] if v is not None];require(vals,'no numeric heatmap data');a,b=min(vals),max(vals);b=b if b>a else a+1;w=.76/N;h=.72/len(ss)
  for j,s in enumerate(ss):
   text(.01,.12+j*h,.19,h,s['name'],'right',11)
   for i,v in enumerate(s['values']):
    x=.22+i*w;y=.12+j*h;p=(v-a)/(b-a) if v is not None else 0;color='#D9DEE2' if v is None else '#%02X%02X%02X'%(int(235-185*p),int(246-113*p),int(249-92*p));rect(x,y,w*.98,h*.97,color);text(x,y,w*.98,h*.97,'N/A' if v is None else label(v),'center',11,label_color(color))
  for i,k in enumerate(cats):text(.22+i*w,.85,w,.085,k,'center',10)
  text(.01,.94,.98,.05,u+' / '+label(a)+' ~ '+label(b),size=10)
 elif t=='treemap':
  # Slice-and-dice exact area partition, not a squarified optimization.
  values=ss[0]['values'];total=sum(values);x=0
  for i,v in enumerate(values):
   w=v/total;rect(x,.09,w,.82,col(i),'#FFFFFF');
   if w>=.07:text(x+.003,.31,max(.001,w-.006),.3,cats[i]+'\n'+label(v),'center',11,label_color(col(i)),True)
   x+=w
  text(.01,.94,.98,.05,u,size=10)
 elif t=='gantt':
  tasks=c['tasks'];a=min(r['start'] for r in tasks);b=max(r['end'] for r in tasks);b=b if b>a else a+1;H=.75/len(tasks)
  for k in range(5):x=.24+.72*k/4;line(x,.10,x,.87,'#D0DCE2',.6);text(x-.04,.89,.08,.045,label(a+(b-a)*k/4),'center',10)
  for i,r in enumerate(tasks):y=.1+(i+.5)*H;text(.005,y-H/2,.22,H,r['label'],'right',11);x=.24+.72*(r['start']-a)/(b-a);X=.24+.72*(r['end']-a)/(b-a);rect(x,y-H*.25,max(X-x,.003),H*.5,col(i));text(x,y-H*.22,max(.035,X-x),H*.44,label(r['start'])+'–'+label(r['end']),'center',10,label_color(col(i)))
  text(.01,.94,.98,.05,u,size=10)
 elif t=='sankey':
  # Linear bands with exact widths; crossing reduction is not automatic.
  nodes=c['nodes'];edges=c['edges'];stages=sorted(set(n['stage'] for n in nodes));st={k:[n for n in nodes if n['stage']==k] for k in stages};incoming=Counter();outgoing=Counter()
  for e in edges:outgoing[e['source']]+=e['value'];incoming[e['target']]+=e['value']
  denom=max(sum(max(incoming[n['id']],outgoing[n['id']]) for n in st[k]) for k in stages);require(denom>0,'no flow');scale=.62/denom;pos={}
  for j,k in enumerate(stages):
   y=.12;x=.08+.84*j/max(1,len(stages)-1);gap=.12/max(1,len(st[k])-1)
   for n in st[k]:h=scale*max(incoming[n['id']],outgoing[n['id']]);pos[n['id']]=(x,y,h);y+=h+gap
  src=Counter();dst=Counter()
  for e in edges:
   x,y,h=pos[e['source']];X,Y,H=pos[e['target']];w=e['value']*scale;ys=y+src[e['source']];yt=Y+dst[e['target']];src[e['source']]+=w;dst[e['target']]+=w;poly([(x+.015,ys),(X,yt),(X,yt+w),(x+.015,ys+w)],'#9BBCC8')
  for i,n in enumerate(nodes):x,y,h=pos[n['id']];rect(x,y,.016,h,col(i));text(max(.0,x-.07),max(.0,y-.06),.15,.055,n['label'],'center',10)
  text(.01,.94,.98,.05,u,size=10)
 return m

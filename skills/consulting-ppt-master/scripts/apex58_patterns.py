"""Data-bound 60-pattern compiler for the reference 7-Layer renderer.
Each pattern has an explicit input contract. Never supplies business facts or invents edges/values.
Output is REVIEW_ONLY until premium generation, exact source trace and actual visual gates pass.
"""
import argparse,math,collections,re,copy
from pathlib import Path
from apex56_integrity import load,save,DOTS
from apex56_scene import validate_scene,render,box_ok
from apex56_charts import validate as validate_chart,NATIVE,PALETTE
# Catalog IDs remain stable; shared geometry primitives intentionally preserve differing semantic data contracts.
NAMES=['전략 하우스','핵심 가치 맵','전략 필러','목표체계도','전략 캔버스','가치사슬','전략 포트폴리오','핵심 성공요인 맵','전략 피라미드','전략 매핑','스텝 플로우','스윔레인','BPMN형 도식','조건 분기','서비스 블루프린트','업무 여정지도','입력 처리 출력','피드백 루프','운영 생애주기','상태전이도','레이어 아키텍처','허브 앤 스포크','Dual-Site 토폴로지','네트워크 토폴로지','아이소메트릭 인프라','시스템 컨텍스트 맵','데이터 흐름도','서비스 의존성 맵','Trust Boundary','배치 아키텍처','막대차트','누적막대','도넛차트','워터폴','범프차트','히트맵','산점도','버블차트','덤벨차트','스몰멀티플','As-Is/To-Be','Gap Matrix','대안비교표','의사결정 트리','2x2 매트릭스','위험 매트릭스','평가 스코어카드','우선순위 매트릭스','비용 구성도','요구사항 커버리지','로드맵','마일스톤 타임라인','Gantt Chart','RACI Matrix','Stage-Gate','산출물 맵','Traceability Chain','KPI Dashboard','Hero Metric','Editorial Bento']
CATALOG={f'P{i+1:02}':n for i,n in enumerate(NAMES)}
CHARTS={'P05':'line','P31':'bar','P32':'stacked_column','P33':'doughnut','P34':'waterfall','P35':'bump','P36':'heatmap','P37':'scatter','P39':'dumbbell','P49':'treemap','P53':'gantt'}
MATRICES={'P08','P10','P15','P16','P42','P43','P47','P50','P54'}
GRAPHS={'P02','P04','P13','P14','P20','P22','P24','P26','P27','P28','P44'}
ZONES={'P23','P29','P30'}
GROUPS={'P07','P56'}
NAVY='#14374D';INK='#233D50';TEAL='#167E8B';LIGHT='#EDF4F6';SLATE='#5D7788';GOLD='#B17A37';WHITE='#FFFFFF';RULE='#CAD9E0'

def req(ok,msg):
 if not ok:raise ValueError(msg)
def stext(v):req(isinstance(v,str) and v.strip() and not any(c in v for c in DOTS),'nonempty authored text without middle dot required');return v
def num(v):return type(v) in (int,float) and math.isfinite(v)
def fmt(v):return format(v,'.9g')
def listn(v,minn,maxn,label):req(isinstance(v,list) and minn<=len(v)<=maxn,f'{label} count must be {minn}..{maxn}');return v

class Builder:
 def __init__(self,p,i):
  self.p=p;self.sid=set(p['source_ids']);req(bool(self.sid) and all(isinstance(x,str) and x for x in self.sid),'source IDs required');self.s={'id':p.get('id',f'slide-{i}'),'message':stext(p['message']),'source_ids':p['source_ids'],'notes':p.get('notes',''),'elements':[]};self.i=0;self.add('rect','master',[0,0,1280,720],fill=WHITE);self.add('rect','composition',[55,42,10,54],fill=TEAL);self.text([80,32,1135,80],p['message'],29,bold=True);self.text([80,118,1130,30],CATALOG[p['pattern']],13,color=SLATE);self.line(80,157,1200,157,RULE);self.text([80,671,1130,23],p['pattern'],11,color=SLATE)
 def sources(self,ids):
  req(isinstance(ids,list) and ids and set(ids)<=self.sid,'element source IDs must bind to slide');return ids
 def add(self,t,layer,box=None,**d):
  self.i+=1;e={'id':d.pop('id','p'+str(self.i)),'type':t,'layer':layer};e.update(d)
  if box is not None:req(box_ok(box),'geometry outside canvas '+str(box));e['box']=box
  if e.get('text') is not None:stext(e['text']);e['source_ids']=self.sources(e.get('source_ids',self.p['source_ids']))
  self.s['elements'].append(e);return e
 def text(self,b,t,size=17,**kw):return self.add('text','information',b,text=stext(t),size=size,color=kw.pop('color',INK),**kw)
 def node(self,b,t,ids,fill=LIGHT,**kw):return self.add('rect','semantic',b,text=stext(t),size=kw.pop('size',17),color=kw.pop('color',INK),fill=fill,stroke=kw.pop('stroke',None),align=kw.pop('align','center'),source_ids=self.sources(ids),**kw)
 def item(self,it):
  req(isinstance(it,dict) and isinstance(it.get('id'),str) and it['id'],'item ID required');stext(it['label']);self.sources(it['source_ids']);return it
 def items(self,items=None,minn=2,maxn=8):
  a=listn(self.p.get('items') if items is None else items,minn,maxn,'items');[self.item(x) for x in a];req(len({x['id'] for x in a})==len(a),'duplicate item ID');return a
 def line(self,x,y,X,Y,c=SLATE,width=1.2):return self.add('line','semantic',x1=x,y1=y,x2=X,y2=Y,color=c,width=width)
 def edge(self,a,b,ids,directed=True):
  x,y,w,h=a['box'];X,Y,W,H=b['box'];dx=X+W/2-x-w/2;dy=Y+H/2-y-h/2
  ports=(3,1) if abs(dx)>=abs(dy) and dx>0 else (1,3) if abs(dx)>=abs(dy) else (2,0) if dy>0 else (0,2)
  return self.add('connector','semantic',**{'from':a['id'],'to':b['id'],'from_port':ports[0],'to_port':ports[1],'directed':directed,'source_ids':self.sources(ids),'color':TEAL,'width':1.5})
 def chart(self,c,box=[80,180,1120,460],native=True):
  validate_chart(c);self.sources(c['source_ids']);return self.add('chart','information',box,chart=c,editability='native' if native and c['type'] in NATIVE else 'vector')
 def chain(self,items,y=320,numbered=False,loop=False):
  n=len(items);g=44;w=(1120-g*(n-1))/n;nodes=[]
  for j,it in enumerate(items):
   x=80+j*(w+g)
   if numbered:self.text([x,y-65,w,45],str(j+1).zfill(2),26,color=TEAL,bold=True,source_ids=it['source_ids'])
   nodes.append(self.node([x,y,w,92],it['label'],it['source_ids'],fill=NAVY if j==n-1 else LIGHT,color=WHITE if j==n-1 else INK,stage=j+1,size=17))
  # Sequence is explicit in ordered items. No inferred extra edges, except explicit loop flag for feedback pattern.
  for a,b,it in zip(nodes,nodes[1:],items[1:]):self.edge(a,b,it['source_ids'])
  if loop:
   self.line(1200,y+110,1200,y+178,TEAL,2);self.line(1200,y+178,80,y+178,TEAL,2);self.line(80,y+178,80,y+110,TEAL,2);self.text([370,y+185,540,36],stext(self.p['return_label']),15,color=TEAL,align='center')
  return nodes
 def matrix(self,headers,rows,box=[80,200,1120,415],style='matrix'):
  listn(headers,2,8,'matrix headers');listn(rows,1,10,'matrix rows');[stext(x) for x in headers];n=len(headers);x,y,w,h=box;rh=h/(len(rows)+1);cw=w/n
  for j,head in enumerate(headers):self.node([x+j*cw+2,y,cw-4,rh-3],head,self.p['source_ids'],NAVY,color=WHITE,size=14,bold=True)
  for i,row in enumerate(rows):
   req(isinstance(row,dict) and len(row.get('cells',[]))==n,'row width mismatch');ids=self.sources(row['source_ids'])
   for j,v in enumerate(row['cells']):
    req(isinstance(v,str),'matrix cells must be explicit text');label=v if v else ' ';fill=LIGHT if i%2==0 else '#F8FAFB';
    if style=='raci' and j>0:req(v in ('','R','A','C','I','RA','AR'),'invalid RACI cell');fill={'R':'#D2EBE9','A':'#DCE6F3','C':'#F7EBD6','I':'#E9EDF0','RA':'#CBE3E6','AR':'#CBE3E6'}.get(v,fill)
    if v:self.node([x+j*cw+2,y+(i+1)*rh,cw-4,rh-3],v,ids,fill,size=13,align='left' if j==0 else 'center')
    else:self.add('rect','semantic',[x+j*cw+2,y+(i+1)*rh,cw-4,rh-3],fill=fill)
 def structured_matrix(self,headers,rows,style):
  """Semantic table families. No inferred statuses or fabricated chronology.
  Every source cell is retained verbatim as a native text object; headers are shared source labels.
  """
  listn(headers,2,8,'matrix headers');listn(rows,1,10,'matrix rows');[stext(x) for x in headers]
  n=len(headers);nr=len(rows);x,y,w,h=80,196,1120,418
  for row in rows:
   req(isinstance(row,dict) and len(row.get('cells',[]))==n and all(isinstance(v,str) for v in row['cells']),'invalid structured matrix row');self.sources(row['source_ids'])
  if style=='journey':
   # Phase columns with an observation axis. Read stages left to right without inventing edges.
   left=180;gap=15;cw=(w-left-gap*(n-1))/(n-1);rh=340/nr
   self.text([x,y,left-12,48],headers[0],16,bold=True,color=SLATE)
   for j,head in enumerate(headers[1:]):
    X=x+left+gap+j*(cw+gap);self.add('rect','composition',[X,y,cw,h],fill='#F3F7F9');self.text([X+10,y+5,cw-20,46],head,17,bold=True,align='center');self.line(X+12,y+57,X+cw-12,y+57,TEAL,2)
   for i,row in enumerate(rows):
    Y=y+68+i*rh;v=row['cells'][0]
    if v:self.text([x,Y,left-12,rh-4],v,15,bold=True,source_ids=row['source_ids'])
    for j,v in enumerate(row['cells'][1:]):
     X=x+left+gap+j*(cw+gap)
     if v:self.text([X+10,Y,cw-20,rh-4],v,14,align='center',source_ids=row['source_ids'])
  elif style in ('blueprint','roadmap'):
   # Workstreams occupy explicit lanes, activities retain the supplied column association.
   left=230;gap=14;cw=(w-left-gap*(n-1))/(n-1);rh=350/nr
   self.text([x,y,left-12,48],headers[0],16,bold=True,color=SLATE)
   for j,head in enumerate(headers[1:]):
    X=x+left+gap+j*(cw+gap);self.text([X,y,cw,49],head,15,bold=True,align='center');self.line(X+8,y+53,X+cw-8,y+53,TEAL,2)
   for i,row in enumerate(rows):
    Y=y+62+i*rh;v=row['cells'][0]
    self.add('rect','composition',[x,Y,w,rh-8],fill='#F3F7F9' if i%2==0 else '#FAFCFD')
    if v:self.node([x+4,Y+5,left-12,rh-18],v,row['source_ids'],NAVY,color=WHITE,size=14)
    for j,v in enumerate(row['cells'][1:]):
     X=x+left+gap+j*(cw+gap)
     if v:self.node([X+4,Y+5,cw-8,rh-18],v,row['source_ids'],'#DCECEB' if style=='roadmap' else WHITE,stroke=RULE,size=14)
  elif style in ('factor','scorecard','coverage','gap'):
   # Editorial rows: separate row labels and values. Scores/statuses never inferred from text.
   left=290 if style=='factor' else 240;gap=16;cw=(w-left-gap*(n-1))/(n-1);rh=345/nr
   self.text([x,y,left-12,46],headers[0],16,bold=True,color=SLATE)
   for j,head in enumerate(headers[1:]):
    X=x+left+gap+j*(cw+gap);self.text([X,y,cw,46],head,15,bold=True,align='center')
   self.line(x,y+54,x+w,y+54,TEAL,2)
   for i,row in enumerate(rows):
    Y=y+62+i*rh;v=row['cells'][0]
    if v:self.text([x+6,Y,left-18,rh-5],v,16,bold=True,source_ids=row['source_ids'])
    for j,v in enumerate(row['cells'][1:]):
     X=x+left+gap+j*(cw+gap)
     if v:
      if style=='coverage':self.node([X+4,Y+6,cw-8,rh-19],v,row['source_ids'],WHITE,stroke=RULE,size=14)
      elif style=='scorecard':self.node([X+4,Y+6,cw-8,rh-19],v,row['source_ids'],LIGHT,size=16,bold=True)
      elif style=='gap':self.node([X+4,Y+6,cw-8,rh-19],v,row['source_ids'],LIGHT if j==0 else '#E2F0EF',size=14)
      else:self.text([X+8,Y+3,cw-16,rh-11],v,15,align='center',source_ids=row['source_ids'])
    self.line(x,Y+rh-2,x+w,Y+rh-2,RULE,.8)
  else:raise ValueError('unknown structured matrix style')
 def graph(self,radial=False,tree=False):
  items=self.items(minn=2,maxn=12);edges=listn(self.p.get('edges'),1,28,'edges');nodes={};ids={it['id'] for it in items};seen=set()
  for e in edges:req(e['from'] in ids and e['to'] in ids and e['from']!=e['to'] and (e['from'],e['to']) not in seen,'invalid/duplicate graph edge');seen.add((e['from'],e['to']));self.sources(e['source_ids']);req(type(e.get('directed')) is bool,'explicit directed flag')
  if radial:
   req(3<=len(items)<=8,'radial graph requires 3..8 nodes');center=self.p['center_id'];req(center in ids,'center node missing');others=[it for it in items if it['id']!=center];c=next(it for it in items if it['id']==center);nodes[center]=self.node([510,350,260,96],c['label'],c['source_ids'],NAVY,color=WHITE,size=19)
   for j,it in enumerate(others):a=-math.pi/2+2*math.pi*j/len(others);x=640+465*math.cos(a)-104;y=398+170*math.sin(a)-36;nodes[it['id']]=self.node([x,y,208,72],it['label'],it['source_ids'],LIGHT,size=15)
  else:
   by=collections.defaultdict(list)
   for it in items:req(type(it.get('level')) is int and 0<=it['level']<=4,'explicit graph level required');by[it['level']].append(it)
   levels=sorted(by);req(levels==list(range(len(levels))) and all(len(v)<=4 for v in by.values()),'graph levels must be contiguous, at most four per level')
   if tree:
    indeg=collections.Counter(e['to'] for e in edges);req(sum(1 for it in items if not indeg[it['id']])==1 and all(v==1 for v in indeg.values()) and len(edges)==len(items)-1,'tree must have one root and one parent per child');m={it['id']:it['level'] for it in items};req(all(m[e['from']]<m[e['to']] for e in edges),'tree edge must progress levels')
   from apex59_layout import layout
   pref='horizontal' if self.p['pattern'] in ('P13','P20','P27','P28') else 'vertical' if tree else 'auto'
   opt=layout(by,edges,pref);self.s['layout_evidence']={k:v for k,v in opt.items() if k!='boxes'}
   for k,group in sorted(by.items()):
    for it in group:nodes[it['id']]=self.node(opt['boxes'][it['id']],it['label'],it['source_ids'],NAVY if k==0 else LIGHT,color=WHITE if k==0 else INK,size=15,stage=k)
  for e in edges:self.edge(nodes[e['from']],nodes[e['to']],e['source_ids'],e['directed'])
 def groups(self,zones=False):
  groups=listn(self.p['groups'],2,4,'groups');n=len(groups);gap=26;w=(1120-gap*(n-1))/n;nodes={}
  for i,g in enumerate(groups):
   ids=self.sources(g['source_ids']);x=80+i*(w+gap);self.add('rect','composition',[x,205,w,410],fill='#F4F7F9',stroke=RULE);self.text([x+14,218,w-28,52],stext(g['label']),19,bold=True,source_ids=ids);self.line(x+14,279,x+w-14,279,TEAL,2)
   a=self.items(g['items'],1,4);h=min(74,290/len(a)-9)
   for j,it in enumerate(a):req(it['id'] not in nodes,'duplicate grouped node');nodes[it['id']]=self.node([x+20,294+j*(h+12),w-40,h],it['label'],it['source_ids'],WHITE,stroke=RULE,size=15)
  if zones:
   edges=self.p.get('edges');req(isinstance(edges,list),'explicit zone edges required (empty means none)')
   for e in edges:req(e['from'] in nodes and e['to'] in nodes and e['from']!=e['to'] and type(e.get('directed')) is bool,'invalid zone edge');self.edge(nodes[e['from']],nodes[e['to']],e['source_ids'],e['directed'])
 def quadrants(self):
  xs=stext(self.p['x_label']);ys=stext(self.p['y_label']);bounds=self.p['bounds'];req(isinstance(bounds,list) and len(bounds)==4 and all(num(v) for v in bounds) and bounds[0]<bounds[1] and bounds[2]<bounds[3],'explicit numeric bounds required');a,b,c,d=bounds;points=listn(self.p['points'],1,12,'points');x0,y0,w,h=260,205,770,380
  for i in range(2):
   for j in range(2):self.add('rect','composition',[x0+i*w/2,y0+j*h/2,w/2,h/2],fill=[['#F3F6F8','#EAF4F1'],['#F8EEDC','#E5F0F0']][i][j],stroke=RULE)
  self.text([x0,600,w,42],xs+' ('+fmt(a)+' ~ '+fmt(b)+')',14,align='center');self.text([80,340,165,90],ys+'\n'+fmt(c)+' ~ '+fmt(d),14,align='center')
  for k,p in enumerate(points):req(num(p['x']) and num(p['y']) and a<=p['x']<=b and c<=p['y']<=d,'point outside bounds');px=x0+(p['x']-a)/(b-a)*w;py=y0+h-(p['y']-c)/(d-c)*h;self.add('ellipse','semantic',[px-8,py-8,16,16],fill=PALETTE[k%len(PALETTE)]);self.text([min(px+12,1090),max(170,py-18),110,40],stext(p['label']),12,source_ids=self.sources(p['source_ids']))
 def metric(self,metrics,hero=False):
  n=len(metrics);req(1<=n<=4,'metrics count 1..4');w=(1120-30*(n-1))/n
  for i,m in enumerate(metrics):req(num(m['value']),'metric value must be numeric');ids=self.sources(m['source_ids']);x=80+i*(w+30);self.text([x,235,w,70],stext(m['label']),21,bold=True,source_ids=ids);self.text([x,320,w,135],fmt(m['value'])+' '+stext(m['unit']),52 if hero else 38,color=TEAL,bold=True,source_ids=ids);self.line(x,480,x+w,480,RULE)
   
 def build(self):
  p=self.p;pid=p['pattern'];req(pid in CATALOG,'unknown pattern')
  if pid in CHARTS:
   c=copy.deepcopy(p['chart']);req(c['type']==CHARTS[pid],'chart type mismatch for pattern');self.chart(c)
  elif pid in {'P08','P15','P16','P42','P47','P50','P51'}:
   self.structured_matrix(p['headers'],p['rows'],{'P08':'factor','P15':'blueprint','P16':'journey','P42':'gap','P47':'scorecard','P50':'coverage','P51':'roadmap'}[pid])
  elif pid in MATRICES:self.matrix(p['headers'],p['rows'],style='raci' if pid=='P54' else 'matrix')
  elif pid in GRAPHS:self.graph(radial=pid in ('P02','P22','P26'),tree=pid in ('P04','P44'))
  elif pid in ZONES:self.groups(True)
  elif pid in GROUPS:self.groups(False)
  elif pid=='P01':
   a=self.items(minn=2,maxn=5);self.node([225,205,830,78],stext(p['goal']),p['source_ids'],NAVY,color=WHITE,size=22,bold=True);w=(1120-24*(len(a)-1))/len(a)
   for i,it in enumerate(a):self.node([80+i*(w+24),310,w,195],it['label'],it['source_ids'],LIGHT,size=20)
   self.node([80,535,1120,77],stext(p['foundation']),p['source_ids'],TEAL,color=WHITE,size=18)
  elif pid=='P03':
   a=self.items(minn=2,maxn=5);w=(1120-28*(len(a)-1))/len(a)
   for i,it in enumerate(a):x=80+i*(w+28);self.text([x,220,w,105],str(i+1).zfill(2),52,color=TEAL,bold=True);self.line(x,340,x+w,340,RULE,2);self.text([x,358,w,126],it['label'],23,bold=True,source_ids=it['source_ids']);self.text([x,510,w,90],stext(it['detail']),15,source_ids=it['source_ids'])
  elif pid=='P09':
   a=self.items(minn=2,maxn=5)
   for i,it in enumerate(a):w=350+720*i/max(1,len(a)-1);h=390/len(a)-10;self.node([640-w/2,205+i*(h+10),w,h],it['label'],it['source_ids'],NAVY if i==0 else LIGHT,color=WHITE if i==0 else INK,size=18)
  elif pid in ('P06','P11','P17','P18','P55','P57'):
   a=self.items(minn=3 if pid=='P17' else 2,maxn=3 if pid=='P17' else 6);nodes=self.chain(a,numbered=pid in ('P11','P55','P57'),loop=pid=='P18')
   if pid=='P55':
    for i,it in enumerate(a):self.text([nodes[i]['box'][0],452,nodes[i]['box'][2],72],stext(it['gate']),14,align='center',source_ids=it['source_ids'])
  elif pid=='P12':
   lanes=listn(p['lanes'],2,5,'lanes');a=self.items(minn=2,maxn=6);req(all(x.get('lane') in lanes for x in a),'unknown swimlane');nodes=[];h=390/len(lanes);w=(920-24*(len(a)-1))/len(a)
   for j,l in enumerate(lanes):self.node([80,205+j*h,150,h-5],stext(l),p['source_ids'],NAVY,color=WHITE,size=14);self.add('rect','composition',[240,205+j*h,960,h-5],fill='#F4F7F9')
   for i,it in enumerate(a):j=lanes.index(it['lane']);nodes.append(self.node([256+i*(w+24),205+j*h+10,w,h-25],it['label'],it['source_ids'],LIGHT,size=14))
   for i in range(len(nodes)-1):self.edge(nodes[i],nodes[i+1],a[i+1]['source_ids'])
  elif pid=='P19':
   a=self.items(minn=3,maxn=6);nodes=[]
   for i,it in enumerate(a):theta=-math.pi/2+2*math.pi*i/len(a);nodes.append(self.node([640+440*math.cos(theta)-100,400+170*math.sin(theta)-34,200,68],it['label'],it['source_ids'],LIGHT,size=15,stage=i))
   for i in range(len(a)):self.edge(nodes[i],nodes[(i+1)%len(a)],a[(i+1)%len(a)]['source_ids'])
  elif pid=='P21':
   a=self.items(minn=2,maxn=7);h=410/len(a)-8
   for i,it in enumerate(a):self.node([150,205+i*(h+8),980,h],it['label'],it['source_ids'],NAVY if i==0 else LIGHT,color=WHITE if i==0 else INK,size=17)
  elif pid=='P25':
   a=self.items(minn=2,maxn=4);w=1120/len(a)
   for i,it in enumerate(a):x=80+i*w+20;y=330;ww=w-70;self.add('polygon','semantic',points=[(x,y),(x+40,y-45),(x+ww+40,y-45),(x+ww,y)],fill='#B2D3D8');self.add('polygon','semantic',points=[(x+ww,y),(x+ww+40,y-45),(x+ww+40,y+125),(x+ww,y+170)],fill='#8CB9C3');self.node([x,y,ww,170],it['label'],it['source_ids'],LIGHT,size=18)
  elif pid=='P38':
   points=listn(p['points'],1,14,'bubbles');bounds=p['bounds'];req(len(bounds)==4 and all(num(v) for v in bounds) and bounds[0]<bounds[1] and bounds[2]<bounds[3],'bubble bounds invalid');a,b,c,d=bounds;req(all(num(q['size']) and q['size']>0 for q in points),'positive bubble sizes required');maxsize=max(q['size'] for q in points)
   self.line(180,580,1160,580);self.line(180,580,180,205);self.text([180,598,980,42],stext(p['x_label'])+' '+fmt(a)+' ~ '+fmt(b),14,align='center');self.text([80,330,90,100],stext(p['y_label'])+'\n'+fmt(c)+' ~ '+fmt(d),14,align='center')
   for i,q in enumerate(points):req(num(q['x']) and num(q['y']) and a<=q['x']<=b and c<=q['y']<=d,'bubble outside bounds');r=38*math.sqrt(q['size']/maxsize);x=220+(q['x']-a)/(b-a)*900;y=540-(q['y']-c)/(d-c)*295;self.add('ellipse','semantic',[x-r,y-r,2*r,2*r],fill=PALETTE[i%len(PALETTE)]);self.text([min(x+r+7,1100),y-20,115,40],stext(q['label'])+' '+fmt(q['size']),11,source_ids=self.sources(q['source_ids']))
  elif pid=='P40':
   a=listn(p['charts'],2,4,'small multiples');typ=a[0]['type'];req(all(c['type']==typ and c['unit']==a[0]['unit'] and c.get('categories')==a[0].get('categories') for c in a),'small multiples require same units/type/categories');req(all(c.get('series') for c in a),'series required');# common domain only for same maxima/minima in this renderer; reject mismatched scales
   def domain(c):vs=[v for s in c['series'] for v in s.get('values',[]) if v is not None];req(vs,'small multiples numeric series required');return min(0,min(vs)),max(0,max(vs))
   req(typ in ('bar','column','line'),'small multiples chart type unsupported')
   domains=[domain(c) for c in a];lo=min(d[0] for d in domains);hi=max(d[1] for d in domains);hi=hi if hi>lo else lo+1
   for i,c0 in enumerate(a):
    c=copy.deepcopy(c0);c['shared_domain']=[lo,hi];cols=2;w=548;h=195 if len(a)>2 else 400;x=80+i%cols*572;y=195+i//cols*230
    title=c.get('panel_label') or ' / '.join(v['name'] for v in c['series']);self.text([x,y,w,28],stext(title),13,bold=True,source_ids=c['source_ids']);self.chart(c,[x,y+30,w,h],False)
  elif pid=='P41':
   a=self.items(minn=2,maxn=2);n0=self.node([80,260,490,250],a[0]['label'],a[0]['source_ids'],LIGHT,size=24);n1=self.node([710,260,490,250],a[1]['label'],a[1]['source_ids'],NAVY,color=WHITE,size=24);self.edge(n0,n1,p['source_ids']);self.text([80,205,490,43],stext(p['before_label']),18,bold=True);self.text([710,205,490,43],stext(p['after_label']),18,bold=True)
  elif pid in ('P45','P46','P48'):self.quadrants()
  elif pid=='P51':
   self.matrix(p['headers'],p['rows'],style='matrix')
  elif pid=='P52':
   a=self.items(minn=2,maxn=6);self.line(130,400,1150,400,TEAL,3)
   for i,it in enumerate(a):x=130+1020*i/(len(a)-1);self.add('ellipse','semantic',[x-9,391,18,18],fill=TEAL);b=[max(80,min(1020,x-90)),250 if i%2==0 else 432,180,110];self.text(b,stext(it['date'])+'\n'+it['label'],14,align='center',source_ids=it['source_ids'])
  elif pid=='P58':self.metric(listn(p['metrics'],2,4,'metrics'))
  elif pid=='P59':self.metric(listn(p['metrics'],1,1,'hero metric'),True)
  elif pid=='P60':
   a=self.items(minn=3,maxn=3);self.node([80,205,610,410],a[0]['label'],a[0]['source_ids'],NAVY,color=WHITE,size=28,bold=True);self.node([716,205,484,192],a[1]['label'],a[1]['source_ids'],LIGHT,size=20);self.node([716,423,484,192],a[2]['label'],a[2]['source_ids'],LIGHT,size=20)
  else:raise ValueError('pattern not implemented '+pid)
  return self.s

def compile_deck(brief,root):
 req(brief.get('schema')=='apex-pattern-brief-v1','invalid pattern brief');slides=brief.get('slides');req(isinstance(slides,list) and 1<=len(slides)<=150,'slide count must be 1..150');sc={'schema':'apex-scene-v1','canvas':[1280,720],'font':brief.get('font','Pretendard'),'assets':{},'slides':[Builder(p,i).build() for i,p in enumerate(slides,1)]};validate_scene(sc,root);return sc
if __name__=='__main__':
 a=argparse.ArgumentParser(description=__doc__);a.add_argument('brief');a.add_argument('--scene',required=True);a.add_argument('--out');x=a.parse_args();p=Path(x.brief);s=compile_deck(load(p),p.parent);save(x.scene,s);print('REVIEW_ONLY pattern scene',len(s['slides']));
 if x.out:print(render(x.scene,x.out))

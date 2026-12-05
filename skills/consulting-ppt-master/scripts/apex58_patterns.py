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
 def node(self,b,t,ids,fill=LIGHT,**kw):return self.add(kw.pop('shape','rect'),'semantic',b,text=stext(t),size=kw.pop('size',17),color=kw.pop('color',INK),fill=fill,stroke=kw.pop('stroke',None),align=kw.pop('align','center'),source_ids=self.sources(ids),**kw)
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
  if style=='factor':
   left=310;gap=18;cw=(w-left-gap*(n-1))/(n-1);rh=350/nr
   self.text([x,y,left-12,46],headers[0],18,bold=True,color=SLATE)
   for j,head in enumerate(headers[1:]):
    X=x+left+gap+j*(cw+gap);self.text([X,y,cw,46],head,16,bold=True,align='center')
   for i,row in enumerate(rows):
    Y=y+62+i*rh;v=row['cells'][0];self.add('rect','composition',[x,Y,w,rh-7],fill='#F3F7F9')
    if v:self.node([x+4,Y+4,left-12,rh-15],v,row['source_ids'],NAVY,color=WHITE,size=17,bold=True)
    for j,v in enumerate(row['cells'][1:]):
     X=x+left+gap+j*(cw+gap)
     if v:self.text([X+8,Y+6,cw-16,rh-19],v,15,align='center',source_ids=row['source_ids'])
  elif style=='journey':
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
  elif style=='blueprint':
   # Frontstage / Backstage / Support lanes with top phase headers and explicit line of visibility.
   left=230;gap=14;cw=(w-left-gap*(n-1))/(n-1);rh=350/nr
   self.text([x,y,left-12,48],headers[0],16,bold=True,color=SLATE)
   for j,head in enumerate(headers[1:]):
    X=x+left+gap+j*(cw+gap);self.node([X+4,y,cw-8,48],head,self.p['source_ids'],NAVY,color=WHITE,size=15,bold=True)
   for i,row in enumerate(rows):
    Y=y+62+i*rh;v=row['cells'][0]
    self.add('rect','composition',[x,Y,w,rh-8],fill='#F3F7F9' if i%2==0 else '#FAFCFD')
    if i==1:self.line(x,Y-4,x+w,Y-4,TEAL,2.5)
    if v:self.node([x+4,Y+5,left-12,rh-18],v,row['source_ids'],'#DCECEB',color=INK,size=14,bold=True)
    for j,v in enumerate(row['cells'][1:]):
     X=x+left+gap+j*(cw+gap)
     if v:self.node([X+4,Y+5,cw-8,rh-18],v,row['source_ids'],WHITE,stroke=RULE,size=14)
  elif style=='roadmap':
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
     if v:self.node([X+4,Y+5,cw-8,rh-18],v,row['source_ids'],'#DCECEB',stroke=RULE,size=14)
  elif style in ('factor','scorecard','coverage','gap','mapping','alternative','responsibility'):
   # Editorial rows: separate row labels and values. Scores/statuses never inferred from text.
   left=290 if style=='factor' else 240;gap=16;cw=(w-left-gap*(n-1))/(n-1);rh=345/nr
   if style=='responsibility':self.add('rect','composition',[x,y,w,46],fill=NAVY)
   self.text([x+6 if style=='responsibility' else x,y,left-18 if style=='responsibility' else left-12,46],headers[0],16,bold=True,color=WHITE if style=='responsibility' else SLATE)
   for j,head in enumerate(headers[1:]):
    X=x+left+gap+j*(cw+gap);
    if style=='alternative':self.node([X,y,cw,46],head,self.p['source_ids'],NAVY,color=WHITE,size=15,bold=True)
    else:self.text([X,y,cw,46],head,15,bold=True,align='center',color=WHITE if style=='responsibility' else INK)
   self.line(x,y+54,x+w,y+54,TEAL,2)
   for i,row in enumerate(rows):
    Y=y+62+i*rh;v=row['cells'][0]
    if style=='responsibility':self.add('rect','composition',[x,Y,w,rh-4],fill='#F3F7F9' if i%2==0 else WHITE)
    if v:
     if style=='responsibility':self.node([x+4,Y+6,left-18,rh-16],v,row['source_ids'],LIGHT,size=15,bold=True)
     else:self.text([x+6,Y,left-18,rh-5],v,16,bold=True,source_ids=row['source_ids'])
    for j,v in enumerate(row['cells'][1:]):
     X=x+left+gap+j*(cw+gap)
     if v:
      if style=='coverage':self.node([X+4,Y+6,cw-8,rh-19],v,row['source_ids'],WHITE,stroke=RULE,size=14)
      elif style=='scorecard':self.text([X+4,Y+6,cw-8,rh-19],v,16,bold=True,align='center',source_ids=row['source_ids'])
      elif style=='alternative':self.node([X+4,Y+6,cw-8,rh-19],v,row['source_ids'],WHITE,stroke=RULE,size=15)
      elif style=='responsibility':
       req(v in ('R','A','C','I','RA','AR'),'invalid RACI cell');size=min(cw-12,rh-20,64);self.node([X+(cw-size)/2,Y+(rh-size)/2,size,size],v,row['source_ids'],{'R':'#D2EBE9','A':'#DCE6F3','C':'#F1E9D6','I':'#E6E9EA','RA':'#D8E9E7','AR':'#D8E9E7'}[v],shape='ellipse',size=14,bold=True)
      elif style=='mapping':self.text([X+8,Y+3,cw-16,rh-11],v,15,align='left',source_ids=row['source_ids'])
      elif style=='gap':self.node([X+4,Y+6,cw-8,rh-19],v,row['source_ids'],LIGHT if j==0 else '#E2F0EF',size=14)
      else:self.text([X+8,Y+3,cw-16,rh-11],v,15,align='center',source_ids=row['source_ids'])
    self.line(x,Y+rh-2,x+w,Y+rh-2,RULE,.8)
  else:raise ValueError('unknown structured matrix style')
 def graph(self,radial=False,tree=False):
  items=self.items(minn=2,maxn=12);edges=listn(self.p.get('edges'),1,28,'edges');nodes={};ids={it['id'] for it in items};seen=set()
  for e in edges:req(e['from'] in ids and e['to'] in ids and e['from']!=e['to'] and (e['from'],e['to']) not in seen,'invalid/duplicate graph edge');seen.add((e['from'],e['to']));self.sources(e['source_ids']);req(type(e.get('directed')) is bool,'explicit directed flag')
  pid=self.p['pattern']
  if radial:
   req(3<=len(items)<=8,'radial graph requires 3..8 nodes');center=self.p['center_id'];req(center in ids,'center node missing');others=[it for it in items if it['id']!=center];c=next(it for it in items if it['id']==center)
   if pid=='P22':
    # One hub, explicit spokes: allocate a separate satellite band, with no invented connections.
    nodes[center]=self.node([90,322,300,146],c['label'],c['source_ids'],NAVY,color=WHITE,size=20)
    cols=1 if len(others)<=4 else 2;rows=math.ceil(len(others)/cols);cw=(690-22*(cols-1))/cols;rh=min(87,355/rows-12)
    for j,it in enumerate(others):x=495+(j%cols)*(cw+22);y=405-(rows*(rh+12)-12)/2+(j//cols)*(rh+12);nodes[it['id']]=self.node([x,y,cw,rh],it['label'],it['source_ids'],LIGHT,size=15)
   elif pid=='P26':
    # Explicit system context: named central system boundary and peer nodes outside it.
    self.add('rect','composition',[425,235,430,335],fill='#F4F8FA',stroke=RULE,width=2)
    nodes[center]=self.node([490,334,300,120],c['label'],c['source_ids'],NAVY,color=WHITE,size=20)
    split=math.ceil(len(others)/2);rh=min(78,350/split-12)
    for j,it in enumerate(others):col=0 if j<split else 1;slot=j if col==0 else j-split;count=split if col==0 else len(others)-split;y=405-(count*(rh+12)-12)/2+slot*(rh+12);nodes[it['id']]=self.node([80 if col==0 else 920,y,280,rh],it['label'],it['source_ids'],WHITE,stroke=RULE,size=15)
   else:
    nodes[center]=self.node([510,350,260,96],c['label'],c['source_ids'],NAVY,color=WHITE,size=19)
    for j,it in enumerate(others):a=-math.pi/2+2*math.pi*j/len(others);x=640+465*math.cos(a)-104;y=398+170*math.sin(a)-36;nodes[it['id']]=self.node([x,y,208,72],it['label'],it['source_ids'],LIGHT,size=15)
  elif pid=='P20':
   # State positions are circular, but every transition is supplied by the source, not inferred.
   req(len(items)<=8,'state ring supports up to eight explicit states')
   for j,it in enumerate(items):
    a=-math.pi/2+2*math.pi*j/len(items);x=640+430*math.cos(a)-100;y=405+155*math.sin(a)-48
    nodes[it['id']]=self.add('ellipse','semantic',[x,y,200,96],text=it['label'],source_ids=it['source_ids'],size=16,align='center',fill=LIGHT,stroke=RULE,color=INK)
  else:
   by=collections.defaultdict(list)
   for it in items:req(type(it.get('level')) is int and 0<=it['level']<=4,'explicit graph level required');by[it['level']].append(it)
   levels=sorted(by);req(levels==list(range(len(levels))) and all(len(v)<=4 for v in by.values()),'graph levels must be contiguous, at most four per level')
   if tree:
    indeg=collections.Counter(e['to'] for e in edges);req(sum(1 for it in items if not indeg[it['id']])==1 and all(v==1 for v in indeg.values()) and len(edges)==len(items)-1,'tree must have one root and one parent per child');m={it['id']:it['level'] for it in items};req(all(m[e['from']]<m[e['to']] for e in edges),'tree edge must progress levels')
   from apex59_layout import layout
   pref='horizontal' if pid in ('P13','P14','P27','P24','P28','P44') else 'vertical' if pid=='P04' else 'auto'
   opt=layout(by,edges,pref);self.s['layout_evidence']={k:v for k,v in opt.items() if k!='boxes'}
   if pid=='P13':
    self.add('rect','composition',[80,190,1120,22],fill=NAVY);self.add('rect','composition',[80,212,1120,416],fill='#F4F8FA',stroke=RULE)
   elif pid=='P44':
    self.add('rect','composition',[600,190,600,434],fill='#F3F7F9',stroke=RULE)
   for k,group in sorted(by.items()):
    if pid=='P28':
     x=min(opt['boxes'][it['id']][0] for it in group);w=max(opt['boxes'][it['id']][0]+opt['boxes'][it['id']][2] for it in group)-x;self.add('rect','composition',[x-8,190,w+16,430],fill='#F4F7F9',stroke=RULE)
    for it in group:
     # A network is expressed as peer nodes; a decision/branch highlights the input decision node.
     # These are visual conventions only: never infer protocol, gateway type or an unprovided edge.
     shape='ellipse' if pid=='P24' or (pid in ('P13','P14','P44') and k==0) else 'rect'
     if pid=='P13':
      fill=TEAL if k==0 else WHITE;stroke=None if k==0 else NAVY;tcol=WHITE if k==0 else INK
     elif pid=='P44':
      fill=WHITE if k==0 else NAVY;stroke=NAVY if k==0 else None;tcol=INK if k==0 else WHITE
     else:
      fill=WHITE if pid=='P27' else NAVY if k==0 else LIGHT;stroke=TEAL if pid=='P27' else None;tcol=WHITE if fill==NAVY else INK
     nodes[it['id']]=self.node(opt['boxes'][it['id']],it['label'],it['source_ids'],fill,color=tcol,stroke=stroke,width=2 if pid=='P44' and k==0 else 1,size=15,stage=k,shape=shape)
  self.graph_edges(nodes,items,edges)
 def graph_edges(self,nodes,items,edges):
  # An explicit relation label is content, not an optional decoration. Reserve a ledger
  # below the graph for all labeled edges, preserving actual endpoints and direction.
  labeled=[e for e in edges if 'label' in e]
  for e in labeled:stext(e['label'])
  if labeled:
   req(len(labeled)<=6,'labeled graph has more than six edges; split or use a detail slide')
   # Rescale node and group geometry only. No change to source topology.
   for el in self.s['elements']:
    b=el.get('box')
    if b and b[1]>=190 and b[1]+b[3]<=645 and el['layer'] in ('composition','semantic','information'):
     b[1]=190+(b[1]-190)*.60;b[3]*=.60
   lookup={it['id']:it['label'] for it in items};self.text([80,475,1120,26],'명시된 연결 조건',15,bold=True,color=TEAL)
   for i,e in enumerate(labeled):
    # Use actual source item IDs, labels and directed relation; no invented edge.
    label=lookup[e['from']]+(' → ' if e['directed'] else ' - ')+lookup[e['to']]+': '+e['label']
    col=i%2;row=i//2;self.text([80+col*570,510+row*46,550,43],label,13,source_ids=e['source_ids'])
  for e in edges:self.edge(nodes[e['from']],nodes[e['to']],e['source_ids'],e['directed'])
  self.s['relation_evidence']=[dict(e) for e in edges]
 def groups(self,zones=False):
  groups=listn(self.p['groups'],2,4,'groups');n=len(groups);gap=26;w=(1120-gap*(n-1))/n;nodes={};pid=self.p['pattern']
  for i,g in enumerate(groups):
   ids=self.sources(g['source_ids']);a=self.items(g['items'],1,4)
   if pid in ('P29','P30'):
    # Explicit security/deployment boundaries as horizontal zones, preserving input memberships.
    h=410/n-8;y=205+i*(h+8);self.add('rect','composition',[80,y,1120,h],fill='#F4F7F9',stroke=TEAL if pid=='P29' else RULE,width=2 if pid=='P29' else 1)
    self.node([90,y+10,228,h-20],stext(g['label']),ids,NAVY if pid=='P30' else '#DCECEB',color=WHITE if pid=='P30' else INK,size=15)
    ww=(850-20*(len(a)-1))/len(a)
    for j,it in enumerate(a):req(it['id'] not in nodes,'duplicate grouped node');nodes[it['id']]=self.node([330+j*(ww+20),y+12,ww,h-24],it['label'],it['source_ids'],WHITE,stroke=RULE,size=14)
   else:
    x=80+i*(w+gap);fill=WHITE if pid in ('P07','P56') else '#F4F7F9';self.add('rect','composition',[x,205,w,410],fill=fill,stroke=RULE)
    if pid=='P07':self.node([x,205,w,72],stext(g['label']),ids,NAVY,color=WHITE,size=18)
    else:self.text([x+14,218,w-28,52],stext(g['label']),19,bold=True,source_ids=ids);self.line(x+14,279,x+w-14,279,TEAL,2)
    h=min(74,290/len(a)-9)
    for j,it in enumerate(a):
     req(it['id'] not in nodes,'duplicate grouped node');yy=294+j*(h+12);nodes[it['id']]=self.node([x+20,yy,w-40,h],it['label'],it['source_ids'],LIGHT if pid in ('P07','P56') else WHITE,stroke=RULE,size=15)
     if pid=='P56':self.add('rect','composition',[x+20,yy,7,h],fill=TEAL)
  if zones or 'edges' in self.p:
   edges=self.p.get('edges');req(isinstance(edges,list),'explicit grouped edges required (empty means none)');seen=set()
   for e in edges:
    k=(e['from'],e['to']);req(e['from'] in nodes and e['to'] in nodes and e['from']!=e['to'] and type(e.get('directed')) is bool and k not in seen,'invalid or duplicate grouped edge');seen.add(k);self.sources(e['source_ids'])
   self.graph_edges(nodes,[it for g in groups for it in g['items']],edges)
 def quadrants(self):
  xs=stext(self.p['x_label']);ys=stext(self.p['y_label']);bounds=self.p['bounds'];req(isinstance(bounds,list) and len(bounds)==4 and all(num(v) for v in bounds) and bounds[0]<bounds[1] and bounds[2]<bounds[3],'explicit numeric bounds required');a,b,c,d=bounds;points=listn(self.p['points'],1,12,'points');x0,y0,w,h=260,205,770,380
  # Supplied decision thresholds override the default midpoint. Do not infer risk or priority levels.
  thresholds=self.p.get('thresholds',[(a+b)/2,(c+d)/2]);req(isinstance(thresholds,list) and len(thresholds)==2 and all(num(t) for t in thresholds) and a<thresholds[0]<b and c<thresholds[1]<d,'invalid decision thresholds');xx=(thresholds[0]-a)/(b-a)*w;yy=(d-thresholds[1])/(d-c)*h
  for i,(X,W) in enumerate([(x0,xx),(x0+xx,w-xx)]):
   for j,(Y,H) in enumerate([(y0,yy),(y0+yy,h-yy)]):self.add('rect','composition',[X,Y,W,H],fill=[['#F3F6F8','#EAF4F1'],['#F8EEDC','#E5F0F0']][i][j],stroke=RULE)
  if 'thresholds' in self.p:
   self.text([max(x0,min(x0+xx-60,x0+w-120)),y0-29,120,24],fmt(thresholds[0]),12,align='center',color=SLATE)
   self.text([x0+w+8,max(y0,min(y0+yy-12,y0+h-24)),150,24],fmt(thresholds[1]),12,color=SLATE)
  self.text([x0,600,w,42],xs+' ('+fmt(a)+' ~ '+fmt(b)+')',14,align='center');self.text([80,340,165,90],ys+'\n'+fmt(c)+' ~ '+fmt(d),14,align='center')
  for k,p in enumerate(points):req(num(p['x']) and num(p['y']) and a<=p['x']<=b and c<=p['y']<=d,'point outside bounds');px=x0+(p['x']-a)/(b-a)*w;py=y0+h-(p['y']-c)/(d-c)*h;self.add('ellipse','semantic',[px-8,py-8,16,16],fill=PALETTE[k%len(PALETTE)]);self.text([min(px+12,1090),max(170,py-18),110,40],stext(p['label']),12,source_ids=self.sources(p['source_ids']))
 def metric(self,metrics,hero=False):
  n=len(metrics);req(1<=n<=4,'metrics count 1..4');w=(1120-30*(n-1))/n
  for i,m in enumerate(metrics):req(num(m['value']),'metric value must be numeric');ids=self.sources(m['source_ids']);x=80+i*(w+30);self.text([x,235,w,70],stext(m['label']),21,bold=True,source_ids=ids);self.text([x,320,w,135],fmt(m['value'])+' '+stext(m['unit']),52 if hero else 38,color=TEAL,bold=True,source_ids=ids);self.line(x,480,x+w,480,RULE)
   
 def build(self):
  p=self.p;pid=p['pattern'];req(pid in CATALOG,'unknown pattern')
  if pid in CHARTS:
   c=copy.deepcopy(p['chart']);req(c['type']==CHARTS[pid],'chart type mismatch for pattern');self.chart(c)
  elif pid=='P47' and 'scores' in p:
   req(not p.get('headers') and not p.get('rows'),'numeric scorecard cannot silently discard categorical rows')
   from apex67_scorecard import render as render_scorecard
   render_scorecard(self)
  elif pid in {'P08','P10','P15','P16','P42','P43','P47','P50','P51','P54'}:
   self.structured_matrix(p['headers'],p['rows'],{'P08':'factor','P10':'mapping','P15':'blueprint','P16':'journey','P42':'gap','P43':'alternative','P47':'scorecard','P50':'coverage','P51':'roadmap','P54':'responsibility'}[pid])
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
  elif pid=='P17':
   a=self.items(minn=3,maxn=3);nodes=[]
   for i,it in enumerate(a):
    x=[80,465,850][i];self.text([x,218,350,52],['INPUT','PROCESS','OUTPUT'][i],19,color=TEAL,bold=True,align='center',source_ids=it['source_ids']);nodes.append(self.node([x,291,350,260],it['label'],it['source_ids'],NAVY if i==1 else LIGHT,color=WHITE if i==1 else INK,size=21))
   for i in range(2):self.edge(nodes[i],nodes[i+1],a[i+1]['source_ids'])
  elif pid=='P11':
   a=self.items(minn=2,maxn=6);nodes=[];h=min(78,410/len(a)-14)
   for i,it in enumerate(a):
    y=205+i*(h+14);self.text([100,y,100,h],str(i+1).zfill(2),26,color=TEAL,bold=True,align='center',source_ids=it['source_ids']);nodes.append(self.node([225,y,930,h],it['label'],it['source_ids'],NAVY if i==len(a)-1 else LIGHT,color=WHITE if i==len(a)-1 else INK,size=18,stage=i+1))
   for i in range(len(nodes)-1):self.edge(nodes[i],nodes[i+1],a[i+1]['source_ids'])
  elif pid=='P18':
   a=self.items(minn=2,maxn=6);nodes=self.chain(a,y=245);ret=self.node([400,500,480,88],stext(p['return_label']),p['source_ids'],TEAL,color=WHITE,size=17);self.edge(nodes[-1],ret,p['source_ids']);self.edge(ret,nodes[0],p['source_ids'])
  elif pid=='P57':
   a=self.items(minn=2,maxn=6);nodes=[];h=min(70,400/len(a)-14)
   for i,it in enumerate(a):
    y=205+i*(h+14);self.text([80,y,180,h],it['id'],15,bold=True,color=TEAL,source_ids=it['source_ids']);nodes.append(self.node([280,y,920,h],it['label'],it['source_ids'],WHITE,stroke=TEAL,size=16,align='left'))
   for i in range(len(nodes)-1):self.edge(nodes[i],nodes[i+1],a[i+1]['source_ids'])
  elif pid=='P06':
   a=self.items(minn=2,maxn=6);self.add('rect','composition',[80,192,1120,24],fill=NAVY);self.add('rect','composition',[80,216,1120,240],fill='#F3F7F9',stroke=RULE);self.chain(a,y=288)
  elif pid=='P55':
   a=self.items(minn=2,maxn=6);nodes=self.chain(a,y=260,numbered=True)
   for i,it in enumerate(a):
    bx,_,bw,_=nodes[i]['box'];self.add('rect','composition',[bx,438,bw,96],fill='#F3F7F9',stroke=TEAL);self.add('rect','composition',[bx,438,bw,10],fill=TEAL);self.text([bx+8,452,bw-16,76],stext(it['gate']),14,align='center',source_ids=it['source_ids'])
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
   for i,it in enumerate(a):
    y=205+i*(h+8);self.add('rect','composition',[250,y,780,h],fill='#F3F7F9',stroke=RULE);self.add('rect','composition',[250,y,12,h],fill=TEAL);self.text([282,y,725,h],it['label'],18,bold=i==0,source_ids=it['source_ids'])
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
  elif pid in ('P45','P46','P48'):
   from apex67_matrix import render as render_matrix
   start_idx=len(self.s['elements']);render_matrix(self)
   if pid=='P46':
    for el in self.s['elements'][start_idx:]:
     if 'box' in el:el['box'][0]+=390 if el['box'][0]<815 else -750
     if el['type']=='line':dx=390 if el['x1']<815 else -750;el['x1']+=dx;el['x2']+=dx
   elif pid=='P48':
    for el in self.s['elements'][start_idx:]:
     if el.get('type')=='text' and el.get('box') and el['box'][0]>=820:el['color']=WHITE
     elif el.get('type')=='line' and el['x1']>=820:el['color']='#3D6278'
    self.i+=1;self.s['elements'].insert(start_idx,{'id':'p'+str(self.i),'type':'rect','layer':'composition','box':[816,178,384,466],'fill':NAVY})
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
 req(brief.get('schema')=='apex-pattern-brief-v1','invalid pattern brief');slides=brief.get('slides');req(isinstance(slides,list) and len(slides)>0,'at least one slide required');sc={'schema':'apex-scene-v1','canvas':[1280,720],'font':brief.get('font','Pretendard'),'assets':{},'slides':[Builder(p,i).build() for i,p in enumerate(slides,1)]};validate_scene(sc,root);return sc
if __name__=='__main__':
 a=argparse.ArgumentParser(description=__doc__);a.add_argument('brief');a.add_argument('--scene',required=True);a.add_argument('--out');x=a.parse_args();p=Path(x.brief);s=compile_deck(load(p),p.parent);save(x.scene,s);print('REVIEW_ONLY pattern scene',len(s['slides']));
 if x.out:print(render(x.scene,x.out))

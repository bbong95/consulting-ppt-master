"""Data-bound scorecard with explicit scale/target and editable native marks."""
import math

def render(b):
 p=b.p
 def assertion(ok,message):
  if not ok:raise ValueError(message)
 scale=p.get('score_scale');assertion(isinstance(scale,list) and len(scale)==2,'explicit score scale required');lo,hi=scale;b.sources(p['source_ids'])
 def num(v):return type(v) in (int,float) and math.isfinite(v)
 assertion(num(lo) and num(hi) and lo<hi and math.isfinite(hi-lo),'invalid score scale')
 unit=p.get('score_unit');assertion(isinstance(unit,str) and unit.strip(),'explicit score unit required')
 rows=p['scores'];assertion(isinstance(rows,list) and 1<=len(rows)<=6,'scorecard requires 1..6 rows');seen=set();evidence=[]
 for i,r in enumerate(rows):
  key=r.get('id');assertion(isinstance(key,str) and key and key not in seen,'duplicate/missing score ID');seen.add(key);ids=b.sources(r['source_ids']);value=r.get('value');target=r.get('target');assertion(num(value) and lo<=value<=hi,'score outside explicit scale');assertion(target is None or num(target) and lo<=target<=hi,'target outside scale');label=r.get('label');assertion(isinstance(label,str) and label.strip(),'score label required')
  rh=390/len(rows);Y=218+i*rh;h=min(32,rh-12);b.text([80,Y,260,rh-8],label,16,bold=True,source_ids=ids);b.add('rect','composition',[365,Y+(rh-h)/2,575,h],fill='#E7EFF2');width=(value-lo)/(hi-lo)*575
  if width>0:b.add('rect','semantic',[365,Y+(rh-h)/2,width,h],fill='#167E8B',source_ids=ids)
  if target is not None:
   X=365+(target-lo)/(hi-lo)*575;b.line(X,Y+(rh-h)/2-3,X,Y+(rh+h)/2+3,'#14374D',2)
  b.text([965,Y,230,rh-8],str(value)+' '+unit+(' / 목표 '+str(target) if target is not None else ''),15,source_ids=ids);evidence.append({'id':key,'value':value,'target':target,'source_ids':ids})
 b.text([365,185,575,25],str(lo)+' ~ '+str(hi)+' '+unit,13,color='#5D7788',align='center');b.s['scorecard_evidence']={'scale':[lo,hi],'unit':unit,'rows':evidence}

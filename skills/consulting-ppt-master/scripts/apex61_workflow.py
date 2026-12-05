"""Source-bound local reference workflow. Actual extraction, candidate renders, comparison,
strict artifact verification and review handoff. This is not premium/locked-template release.
No remote calls, independent agent identity or automatically certified editorial semantics.
"""
from pathlib import Path
import argparse, collections, copy, json, re, math, os
from apex56_integrity import inventory, trace_check, copy_check, norm, sha, save, load, DOTS, output_text_check
from apex56_scene import validate_scene, render
from apex57_pipeline import render_pdf
from apex56_visual_qa import scan
from apex56_browser_qa import inspect
from apex59_scene_contract import audit
from apex57_review import workorder
from apex57_repair import measure

PROFILES={
 'proposal':('제안요청서','평가항목','제안서','입찰','수주'),
 'isp':('정보화전략','목표모델','현황분석','이행계획','ISP','ISMP'),
 'management':('사업관리','일정관리','산출물','품질관리','검사증적'),
 'technical':('아키텍처','재해복구','네트워크','시스템','데이터베이스'),
 'research':('연구','문헌','가설','조사','분석결과'),
}
LAYOUTS=('editorial','two-column','vertical-index')

def require(ok,msg):
 if not ok:raise ValueError(msg)

def classify(inv):
 counts={k:0 for k in PROFILES}
 for u in inv['units']:
  if not u.get('text'):continue
  t=u['text'].casefold()
  for k,words in PROFILES.items():counts[k]+=sum(t.count(w.casefold()) for w in words)
 ranked=sorted(counts,key=lambda k:(-counts[k],k));winner=ranked[0]
 return {'profile_hint':winner if counts[winner]>counts[ranked[1]] and counts[winner]>0 else 'undetermined','keyword_counts':counts,'status':'ADVISORY_ONLY','limitation':'keyword routing, not semantic document classification'}

def bound_path(root,name):
 require(isinstance(name,str) and name and not Path(name).is_absolute(),'relative project input required')
 root=Path(root).resolve();p=root/name
 for parent in [p,*p.parents]:
  if parent==root:break
  require(not parent.is_symlink(),'symlink source rejected')
 p=p.resolve();p.relative_to(root);require(p.is_file(),'missing project input');return p

def source_map(root,project):
 require(project.get('schema')=='apex61-reference-project-v1','invalid project schema')
 require(project.get('scope')=='UNLOCKED_REFERENCE_ONLY','premium or locked-template output must use baseline gated pipeline')
 require(project.get('network')=='OFFLINE','reference workflow is offline only')
 require(isinstance(project.get('sources'),list) and 0<len(project['sources'])<=100,'source list required')
 for x in project['sources']:bound_path(root,x)
 inv=inventory(root,project['sources']);require(not inv['blockers'],'source parser blockers: '+str(inv['blockers']))
 require(inv['units'],'empty inventory');return inv

def verify_sources(root,inv):
 for x in inv['sources']:require(sha(bound_path(root,x['path']))==x['sha256'],'source changed during execution')

def text_unit(u):
 t=u.get('text','').strip();require(t and not u.get('review_required'),'nontext/formula/visual requires separate review')
 require(not any(c in t for c in DOTS),'literal source contains prohibited separator; reviewed copy required')
 return t

def plan_literal(inv,project):
 """Explicit small-source extract mode: one original text unit per body row; no facts invented.
 Complex documents need an explicit editorial plan; do not dump a large RFP into slides.
 """
 units=inv['units'];require(len(units)<=24,'complex source requires explicit editorial mapping')
 for u in units:require(len(text_unit(u))<=160,'long source requires reviewed editorial mapping')
 slides=[];trace=[];by={u['id']:u for u in units}
 # Preserve source ordering. Headline is literal source, other statements are independent quotes.
 for j in range(0,len(units),3):
  group=units[j:j+3];ids=[u['id'] for u in group];i=len(slides)+1
  slides.append({'id':f'R{i:03}','title':text_unit(group[0]),'title_source_id':ids[0],'body':[{'source_id':u['id'],'text':text_unit(u)} for u in group],'profile':'literal_extract'})
  trace.extend({'source_id':k,'status':'direct','slides':[i]} for k in ids)
 return {'slides':slides,'trace':trace}

def plan_explicit(inv,plan):
 by={u['id']:u for u in inv['units']};slides=plan.get('slides');require(isinstance(slides,list) and len(slides)>0,'explicit slides required')
 require(len({s.get('id') for s in slides})==len(slides),'duplicate slide ID')
 trace=plan.get('trace',[]);tc=trace_check(inv,trace,len(slides));require(not tc['errors'],'trace errors: '+str(tc['errors']))
 used=collections.defaultdict(set);result=[]
 for i,s in enumerate(slides,1):
  require(isinstance(s.get('id'),str) and s['id'],'slide ID required')
  sid=s.get('title_source_id');require(sid in by,'title source missing');title=s.get('title');require(isinstance(title,str) and title.strip() and len(title)<=100,'title size invalid')
  body=s.get('body');require(isinstance(body,list) and 1<=len(body)<=6,'1..6 body entries required')
  out={'id':s['id'],'title':title,'title_source_id':sid,'body':[],'profile':'explicit_editorial'}
  def checked(t,k,rec):
   require(k in by and not by[k]['review_required'],'unsupported source for literal/editable text')
   orig=by[k]['text'];require(isinstance(t,str) and t.strip() and len(t)<=320 and not any(c in t for c in DOTS),'authored text invalid')
   if norm(t)!=norm(orig):
    # Rewrite proposals are never accepted on a score alone; explicit review record required.
    cr=copy_check(orig,t,rec.get('protected',[]));require(not cr['errors'],'copy integrity errors: '+str(cr['errors']))
    require(rec.get('semantic_review')=='ACCEPT' and isinstance(rec.get('reviewer'),str) and rec['reviewer'].strip() and isinstance(rec.get('rationale'),str) and rec['rationale'].strip(),'rewritten text requires semantic review record')
   used[k].add(i)
  checked(title,sid,s.get('title_review',{}))
  for b in body:
   checked(b.get('text'),b.get('source_id'),b);out['body'].append({'source_id':b['source_id'],'text':b['text']})
  result.append(out)
 for t in trace:
  k=t['source_id'];status=t['status'];actual=used.get(k,set());planned=set(t.get('slides',[]))
  if status in ('direct','partial','appendix'):require(actual==planned,'trace does not match actual slide content: '+k)
  else:require(not actual,'excluded/reference unit unexpectedly presented: '+k)
  if status=='direct':
   # Direct means source text appears intact on each declared slide; shortened copy is partial.
   for i in planned:
    s=result[i-1];texts=([s['title']] if s['title_source_id']==k else [])+[b['text'] for b in s['body'] if b['source_id']==k]
    require(any(norm(x)==norm(by[k]['text']) for x in texts),'direct trace has only rewritten text: '+k)
 return {'slides':result,'trace':trace}

def scene_for(plan,font,layout,root,font_file):
 require(layout in LAYOUTS,'unknown layout');slides=[]
 for p in plan['slides']:
  src=list(dict.fromkeys([p['title_source_id']]+[b['source_id'] for b in p['body']]));es=[]
  def add(t,layer,box,**kw):
   e={'id':'e'+str(len(es)+1),'type':t,'layer':layer,'box':box,**kw};es.append(e);return e
  def text(b,t,ids,size,bold=False,color='#17394C',align='left'):
   # Measurement is a conservative preflight; actual render checks are separate.
   sizes=[x for x in range(size,13,-1) if measure(t,font_file,x,b)]
   require(sizes,'text cannot fit layout without violating minimum font size')
   return add('text','information',b,text=t,source_ids=ids,size=sizes[0],bold=bold,color=color,align=align)
  add('rect','master',[0,0,1280,720],fill='#FFFFFF')
  title=p['title'];body=p['body'];n=len(body)
  if layout=='editorial':
   add('rect','composition',[0,0,1280,178],fill='#14374D');text([72,40,1136,102],title,[p['title_source_id']],32,True,'#FFFFFF')
   h=480/n
   for j,b in enumerate(body):
    y=206+j*h;add('rect','composition',[72,y,8,h-20],fill='#167E8B');text([102,y+4,1100,h-28],b['text'],[b['source_id']],21)
  elif layout=='two-column':
   add('rect','composition',[0,0,390,720],fill='#14374D');text([34,75,320,555],title,[p['title_source_id']],29,True,'#FFFFFF')
   h=620/n
   for j,b in enumerate(body):
    y=50+j*h;add('rect','composition',[435,y+8,770,h-16],fill='#EEF4F5');text([459,y+17,722,h-34],b['text'],[b['source_id']],21)
  else:
   text([78,32,1124,118],title,[p['title_source_id']],31,True)
   h=482/n
   for j,b in enumerate(body):
    y=184+j*h;add('rect','composition',[80,y+12,66,h-24],fill='#167E8B');add('rect','composition',[160,y+h-5,1040,1],fill='#D5E2E6');text([172,y+6,1020,h-18],b['text'],[b['source_id']],21)
  slides.append({'id':p['id'],'message':title,'notes':'','source_ids':src,'elements':es})
 sc={'schema':'apex-scene-v1','canvas':[1280,720],'font':font,'assets':{},'slides':slides};validate_scene(sc,root);return sc

def screen_scene(sc,root):
 root=Path(root);root.mkdir(parents=True,exist_ok=False);spec=root/'scene.json';save(spec,sc);render(spec,root/'render');out=root/'render';ppt=out/'scene_REVIEW_ONLY.pptx';html=out/'scene_REVIEW_ONLY_ux.html';pdf=out/'actual.pdf';render_pdf(ppt,pdf)
 exp=[[e['text'] for e in s['elements'] if e.get('text')] for s in sc['slides']];struct=audit(spec,ppt,html);tx=output_text_check(ppt,pdf,exp);vis=scan(pdf,out/'visual');b=inspect(html,exp,content_only=True);errors=struct['errors']+tx['errors']+b['errors']+list(map(str,vis['critical']));errors += ['actual PDF font mismatch on slide '+str(x['slide']) for x in vis['pages'] if not x['fonts'] or any(not f.startswith('Pretendard') for f in x['fonts'])];artifacts={k:sha(p) for k,p in [('scene',spec),('pptx',ppt),('html',html),('pdf',pdf)]}
 r={'artifacts':artifacts,'errors':errors,'visual':vis,'structure':struct,'text':tx,'browser':b};save(root/'screen.json',r);return r

def run(project_path,out):
 p=Path(project_path).resolve();root=p.parent;out=Path(out).resolve();require(not out.exists(),'fresh output path required');project=load(p);project_hash=sha(p);inv=source_map(root,project);plan=plan_explicit(inv,project['plan']) if 'plan' in project else plan_literal(inv,project)
 tc=trace_check(inv,plan['trace'],len(plan['slides']));require(not tc['errors'],'trace check failed')
 font=project.get('font','Pretendard');require(font=='Pretendard','reference workflow requires Pretendard');font_file=bound_path(root,project['font_file']);require(sha(font_file)==project.get('font_sha256'),'font hash mismatch')
 from fontTools.ttLib import TTFont
 with TTFont(font_file,lazy=True) as f:
  require((f['name'].getDebugName(16) or f['name'].getDebugName(1))==font and f['OS/2'].usWeightClass==400,'actual Pretendard regular font required')
  cmap=f.getBestCmap();require(all(ord(c) in cmap for s in plan['slides'] for t in [s['title']]+[b['text'] for b in s['body']] for c in t if not c.isspace()),'font missing source glyph')
 # Opt-in lossless pagination: before any rendering, keep reviewed source text,
 # test all three layout capacities, remap source IDs, then run normal actual QA.
 original_plan=copy.deepcopy(plan);pagination=None
 require(type(project.get('auto_paginate',False)) is bool,'auto_paginate must be boolean')
 if project.get('auto_paginate'):
  from apex68_pagination import paginate
  def fits(slide):
   try:
    for layout in LAYOUTS:scene_for({'slides':[slide]},font,layout,root,font_file)
    return True
   except ValueError:return False
  plan,pagination=paginate(inv,plan,fits,project.get('pagination_max_rows',6))
 out.mkdir(parents=True);save(out/'inventory.json',inv);save(out/'plan.json',plan);save(out/'document-profile.json',classify(inv));results=[];scenes={};screens={}
 if pagination is not None:save(out/'original-plan.json',original_plan);save(out/'pagination.json',pagination)
 for layout in LAYOUTS:
  verify_sources(root,inv);require(sha(p)==project_hash and sha(font_file)==project['font_sha256'],'project or font changed');
  try:
   sc=scene_for(plan,font,layout,out,font_file);scenes[layout]=sc;r=screen_scene(sc,out/layout);screens[layout]=r;results.append({'layout':layout,'errors':len(r['errors']),'warnings':len(r['visual']['warnings']),'render_hashes':[x['sha256'] for x in r['visual']['pages']],'score':[len(r['errors']),len(r['visual']['warnings'])]})
  except Exception as e:results.append({'layout':layout,'failure':str(e),'score':[10**9,10**9]})
 save(out/'candidates.json',results);valid=[x for x in results if x['score'][0]==0];require(len(valid)==len(LAYOUTS),'three successful candidate renders required');require(all(len({x['render_hashes'][i] for x in valid})==len(LAYOUTS) for i in range(len(plan['slides']))),'candidate visuals are not distinct');selected=min(valid,key=lambda x:tuple(x['score']));verify_sources(root,inv);require(sha(p)==project_hash and sha(font_file)==project['font_sha256'],'project or font changed')
 # Actual per-slide candidate comparison uses the exact existing perceptual threshold.
 from apex62_diversity import select_mixed,actual_cost
 mixed=select_mixed(screens);save(out/'mixed-selection.json',mixed)
 selected=min(valid,key=lambda x:(actual_cost(screens[x['layout']]),x['layout']))
 merged=copy.deepcopy(scenes[selected['layout']]);merged['slides']=[copy.deepcopy(scenes[n]['slides'][i]) for i,n in enumerate(mixed['layouts'])]
 trial=screen_scene(merged,out/'mixed-trial');selection_mode='mixed';layouts=mixed['layouts'];chosen_scene=merged
 # Never prefer a worse rerender to the best previously screened uniform deck.
 if trial['errors'] or actual_cost(trial)>actual_cost(screens[selected['layout']]):
  chosen_scene=scenes[selected['layout']];selection_mode='uniform-fallback';layouts=[selected['layout']]*len(plan['slides'])
 final=screen_scene(chosen_scene,out/'selected')
 require(actual_cost(final)<=actual_cost(screens[selected['layout']]),'final rerender regressed against actual uniform candidate')
 verify_sources(root,inv);require(sha(p)==project_hash and sha(font_file)==project['font_sha256'],'project or font changed');save(out/'review-workorder.json',workorder(final));report={'status':'BLOCKED' if final['errors'] else 'REVIEW_ONLY','release_eligible':False,'source_count':len(inv['sources']),'source_units':len(inv['units']),'slide_count':len(plan['slides']),'pagination':pagination,'candidate_results':results,'selected_layout':selected['layout'],'selection_mode':selection_mode,'selected_layouts':layouts,'actual_artifact_hashes':final['artifacts'],'final_errors':len(final['errors']),'final_warnings':len(final['visual']['warnings']),'limits':['unlocked reference only; no premium art or template bypass','candidate choice is deterministic screening, not independent visual acceptance','actual native Office and file://, original source visual meaning and G1-G10 remain separate']};save(out/'result.json',report);return report

if __name__=='__main__':
 a=argparse.ArgumentParser(description=__doc__);a.add_argument('project');a.add_argument('--out',required=True);x=a.parse_args();r=run(x.project,x.out);print(json.dumps(r,ensure_ascii=False));raise SystemExit(2)

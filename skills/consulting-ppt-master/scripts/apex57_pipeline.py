"""V5.7 controlled execution: immutable checkpoints, actual renders and direct baseline gates.
Does not certify expert judgement or provider attestation. No automatic FINAL export.
"""
from __future__ import annotations
import argparse, json, sys, subprocess, tempfile, shutil, os, time
from pathlib import Path
from apex56_integrity import load,save,sha,local,output_text_check
from apex_platform import find_libreoffice, is_reparse_link
from apex56 import validated_brief,prepare,build,select
from apex60_state import key as checkpoint_key,code_manifest,save_state,verify_state
HERE=Path(__file__).resolve().parent
STAGES=('PREPARED','CANDIDATES','SELECTED','SCREENED','RELEASE_REVIEW_REQUIRED')

def require(ok,msg):
 if not ok:raise ValueError(msg)
def fingerprints(p,j,brief,r):
 return {'project':sha(p),'brief':sha(brief),'trace':r['trace_sha256'],'sources':{x['path']:x['sha256'] for x in r['inventory']['sources']}}
def context(project):
 p,j,brief,b,expected,r=validated_brief(project);require(not r['errors'],'source/copy errors: '+str(r['errors']));return p,j,brief,b,expected,r,fingerprints(p,j,brief,r)
def digest_tree(root):
 root=Path(root).resolve();require(root.is_dir(),'checkpoint directory missing');result={}
 for p in sorted(root.rglob('*')):
  require(not p.is_symlink(),'checkpoint symlink rejected: '+str(p))
  if p.is_file():result[str(p.relative_to(root))]=sha(p)
 return result
def run_gate(script,args,report,accepted):
 report=Path(report);require(not report.exists(),'stale gate output: '+str(report));src=HERE/script;require(src.is_file(),'baseline executable unavailable: '+script)
 proc=subprocess.run([sys.executable,str(src),*map(str,args)],capture_output=True,text=True,timeout=900)
 rec={'script':script,'script_sha256':sha(src),'returncode':proc.returncode,'stdout':proc.stdout[-2000:],'stderr':proc.stderr[-2000:]}
 if report.is_file():
  result=load(report);rec.update(result=result,report_sha256=sha(report));rec['pass']=proc.returncode==0 and result.get('verdict',result.get('status')) in accepted and not result.get('errors')
 else:rec['pass']=False
 return rec

def bound_artifact(root,obj,target):
 require(isinstance(obj,dict),'artifact declaration missing');p=local(root,obj.get('path',''));require(p.resolve()==Path(target).resolve() and obj.get('sha256')==sha(p),'artifact path/hash mismatch')
def check_checkpoint(root,state):
 for name,dig in state.get('trees',{}).items():require(digest_tree(root/name)==dig,'checkpoint modified: '+name)
 for name,h in state.get('files',{}).items():require(sha(local(root,name))==h,'checkpoint file modified: '+name)

def render_pdf(ppt,pdf):
 from apex65_provenance import safe_render_input
 safe_render_input(ppt)
 lo=find_libreoffice();require(lo,'real renderer not installed');require(not pdf.exists(),'PDF target exists')
 with tempfile.TemporaryDirectory(prefix='apex57-render-') as t,tempfile.TemporaryDirectory(prefix='apex57-profile-') as prof:
  proc=subprocess.run([lo,'-env:UserInstallation='+Path(prof).as_uri(),'--headless','--convert-to','pdf','--outdir',t,str(ppt)],capture_output=True,text=True,timeout=300);f=Path(t)/(ppt.stem+'.pdf');require(proc.returncode==0 and f.is_file(),'render failed: '+proc.stderr[-1000:]);shutil.copyfile(f,pdf)

def archive_failed_gate_attempt(root, result):
 root=Path(root).resolve();gdir=root/'gates'
 if result.get('status')!='BLOCKED' or not gdir.exists():return result
 require(gdir.is_dir() and not gdir.is_symlink(),'unsafe failed gate path')
 archive=root/'gate-attempts';archive.mkdir(exist_ok=True);require(archive.is_dir() and not archive.is_symlink(),'unsafe gate attempts path')
 target=archive/str(time.time_ns());require(not target.exists(),'gate attempt archive collision');gdir.rename(target)
 return {**result,'failed_gate_attempt':str(target.relative_to(root))}

def advance(project,root,selection=None,gate_bundle=None):
 from apex69_run_lock import run_lock
 with run_lock(root) as locked_root:return _advance_locked(project,locked_root,selection,gate_bundle)

def _advance_locked(project,root,selection=None,gate_bundle=None):
 root=Path(root).resolve();root.mkdir(parents=True,exist_ok=True);journal=root/'state.json';p,j,brief,b,expected,r,fp=context(project);key=checkpoint_key();toolchain=code_manifest(HERE.parents[2])
 if journal.exists():
  require(not is_reparse_link(journal),'checkpoint journal must not be a symlink');st=load(journal);require(st.get('schema')=='apex57-state-v1' and st.get('inputs')==fp,'source/brief/trace changed: use new run directory');verify_state(journal,st,key,toolchain);check_checkpoint(root,st)
 else:
  require(not any(root.iterdir()),'new run directory must be empty');st={'schema':'apex57-state-v1','inputs':fp,'stage':'NEW','trees':{},'files':{},'history':[],'toolchain':toolchain};save_state(journal,st,key)
 def checkpoint(stage,report=None,tree=None):
  require(stage==STAGES[len(st['history'])],'out-of-order checkpoint transition')
  st['stage']=stage;st['history'].append({'stage':stage,'time_ns':time.time_ns()})
  if report:st['files'][str(report.relative_to(root))]=sha(report)
  if stage in ('PREPARED','CANDIDATES','SELECTED'):
   b=report.with_suffix('.v55.json');require(b.is_file(),'baseline report missing at checkpoint');st['files'][str(b.relative_to(root))]=sha(b)
  if tree:st['trees'][str(tree.relative_to(root))]=digest_tree(tree)
  require(code_manifest(HERE.parents[2])==toolchain,'execution package changed during run');require(context(project)[-1]==fp,'project or source changed during execution');save_state(journal,st,key)
 if st['stage']=='NEW':
  report=root/'prepare.json';rr=prepare(p,report);baseline=rr.get('baseline') or {};status=baseline.get('status')
  if status!='INTERNAL_BUILD_ALLOWED' or rr.get('errors') or rr.get('baseline_call',{}).get('returncode')!=0:
   return {'status':'BLOCKED_OR_HOST_ASSETS_REQUIRED','detail':rr,'note':'After actual asset binding, restart with new immutable run directory.'}
  checkpoint('PREPARED',report)
 if st['stage']=='PREPARED':
  report=root/'build.json';rr=build(p,root/'candidates',report)
  if rr['status']!='INTERNAL_CANDIDATES_READY':return {'status':'BLOCKED','detail':rr}
  checkpoint('CANDIDATES',report,root/'candidates')
 if st['stage']=='CANDIDATES':
  if not selection:return {'status':'AWAITING_ACTUAL_CANDIDATE_REVIEW','directory':str(root/'candidates'),'resume_enabled':bool(key),'note':'Set caller-held APEX_CHECKPOINT_KEY before starting the run; unsigned checkpoints cannot be resumed.'}
  selected=Path(selection).resolve();selection_hash=sha(selected);report=root/'select.json';rr=select(p,root/'candidates',selected,root/'selected',report);require(sha(selected)==selection_hash,'selection changed during execution')
  if rr['status']!='REVIEW_ONLY_PENDING_FINAL_VERIFICATION':return {'status':'BLOCKED','detail':rr}
  shutil.copyfile(selected,root/'selected/selection-bound.json');require(sha(root/'selected/selection-bound.json')==selection_hash,'selection copy mismatch')
  st['selection_sha256']=selection_hash;checkpoint('SELECTED',report,root/'selected')
 ppt=root/'selected/selected_REVIEW_ONLY.pptx';html=root/'selected/selected_REVIEW_ONLY_ux.html';pdf=root/'actual.pdf'
 if st['stage']=='SELECTED':
  require(ppt.is_file() and html.is_file(),'selected artifacts missing')
  from apex65_provenance import verify_premium_selection
  replay=verify_premium_selection(brief,root/'candidates',root/'selected/selection-bound.json',ppt,html,root/'selected/selected_REVIEW_ONLY.html');require(not replay['model_unverified_slides'],'unverified model cannot proceed')
  render_pdf(ppt,pdf)
  from apex56_visual_qa import scan
  from apex56_browser_qa import inspect
  output=output_text_check(ppt,pdf,expected);visual=scan(pdf,root/'screens');browser=inspect(html,expected);baseline=run_gate('premium_v55.py',['audit',ppt,'--brief',brief,'--html',html,'--report',root/'premium-audit.json'],root/'premium-audit.json',{'VISUAL_STRUCTURE_PASS_INTERNAL_ONLY'})
  errors=output['errors']+browser['errors']+list(map(str,visual['critical']))
  if not baseline['pass'] or baseline.get('result',{}).get('model_unverified_slides'):errors.append('premium audit or verified model record failed')
  report=root/'screen.json';rr={'selection_replay':replay,'status':'BLOCKED' if errors else 'SCREENED_REVIEW_REQUIRED','errors':errors,'output':output,'visual':visual,'browser':browser,'premium':baseline,'artifacts':{k:sha(v) for k,v in [('pptx',ppt),('html',html),('pdf',pdf)]}};save(report,rr)
  from apex57_review import workorder
  save(root/'visual-review-workorder.json',workorder(rr))
  if b.get('model_routing'):
   from apex70_models import vision_order
   save(root/'vision-review-workorder.json',vision_order(b['model_routing'],rr,b))
   st['files']['vision-review-workorder.json']=sha(root/'vision-review-workorder.json')
  if errors:return rr
  st['files']['actual.pdf']=sha(pdf);st['files']['premium-audit.json']=sha(root/'premium-audit.json');st['files']['visual-review-workorder.json']=sha(root/'visual-review-workorder.json');checkpoint('SCREENED',report,root/'screens')
 if st['stage']=='SCREENED':
  if not gate_bundle:return {'status':'AWAITING_BOUND_G1_G10_AND_SPECIALIST_REVIEW','screen':str(root/'screen.json'),'artifact_hashes':{k:sha(v) for k,v in [('pptx',ppt),('html',html),('pdf',pdf)]},'resume_enabled':bool(key)}
  try:
   rr=release_checks(Path(gate_bundle),root,ppt,html,pdf,load(root/'screen.json'),premium_context={'brief':brief,'candidates':root/'candidates','selection':root/'selected/selection-bound.json','raw_html':root/'selected/selected_REVIEW_ONLY.html'})
  except Exception as exc:
   rr={'status':'BLOCKED','errors':[str(exc)]}
  rr=archive_failed_gate_attempt(root,rr)
  check_checkpoint(root,st);report=root/'release-review.json';save(report,rr)
  if rr['status']=='BLOCKED':return rr
  checkpoint('RELEASE_REVIEW_REQUIRED',report,root/'gates');return rr
 return load(root/'release-review.json')

def release_checks(bundle,root,ppt,html,pdf,screen,premium_context=None):
 bundle=bundle.resolve();base=bundle.parent;m=load(bundle);art={'pptx':ppt,'html':html,'pdf':pdf};hashes={k:sha(v) for k,v in art.items()};require(m.get('artifact_hashes')==hashes==screen.get('artifacts'),'stale final artifact bindings');require(not screen['errors'],'screen errors');gdir=root/'gates';require(not gdir.exists(),'gate directory already exists; restart verification in new run');gdir.mkdir();results={};errors=[]
 # All gates use the actual baseline scripts, never just a supplied PASS string.
 from apex63_release import input_file,screen_binding,specialist_contract,layer_composition_binding,composition_review_contract,fresh_layer_browser,reject_fixture_records
 manifests={k:input_file(base,m['manifests'][k]) for k in ('g1g6','g7','g8','g9','g10')}
 g=load(manifests['g1g6']);
 for k,v in art.items():bound_artifact(manifests['g1g6'].parent,g['artifacts'][k],v)
 g=load(manifests['g7']);
 for k in ('pptx','html'):bound_artifact(manifests['g7'].parent,g[k],art[k])
 g=load(manifests['g10']);
 for k,v in art.items():bound_artifact(manifests['g10'].parent,g['artifacts'][k],v)
 # G8/G9 are legacy schema-bound; explicit source/scene inputs are required rather than inferred.
 browser=input_file(base,m['g8_browser']);review=input_file(base,m['g9_review']);review_file=input_file(base,m['specialist_review']);rv=load(review_file);from apex57_review import verify;vr=verify(screen,rv);require(not vr['errors'],'specialist review incomplete: '+str(vr['errors']))
 bound={**manifests,'g8_browser':browser,'g9_review':review,'specialist_review':review_file}
 routed_brief=load(premium_context['brief']) if premium_context else None
 if routed_brief and routed_brief.get('model_routing'):
  bound['vision_review']=input_file(base,m['vision_review'])
 bound_hashes={k:sha(v) for k,v in bound.items()}
 require(len({v.resolve() for v in bound.values()})==len(bound),'evidence roles must be separate files')
 require(m.get('manifest_bindings')==bound_hashes,'gate input hashes missing or stale; bind every manifest and review')
 reject_fixture_records([m]+[load(p) for p in bound.values()])
 strict_hashes,pagehashes=screen_binding(screen,art,root);specialist_contract(rv,strict_hashes,pagehashes);composition_review_contract(load(review),strict_hashes,pagehashes)
 if routed_brief and routed_brief.get('model_routing'):
  from apex70_models import verify_vision,bind_g7
  g7=load(manifests['g7']);rec=bind_g7(routed_brief,Path(premium_context['brief']).parent,g7)
  vision=verify_vision(routed_brief['model_routing'],screen,routed_brief,load(bound['vision_review']),[r['generation_id'] for r in rec]);require(vision['status']=='VISION_RECORD_BOUND_ONLY','independent vision defects remain');save(gdir/'vision-binding.json',vision)
 premium=load(manifests['g8']).get('schema')=='apex66-premium-layer-v1' or load(manifests['g9']).get('schema')=='apex66-premium-composition-v1'
 if premium:
  from apex66_premium_gate import verify_contract,check_browser
  require(premium_context is not None,'premium adapter requires authenticated production context')
  binding=verify_contract(manifests,premium_context,ppt,html,pdf);require(not binding['g8']['model_unverified_slides'],'unverified actual image model blocks premium gate')
 else:
  binding=layer_composition_binding(manifests['g8'],manifests['g9'],ppt,html)
 save(gdir/'cross-gate-binding.json',binding)
 require(load(browser).get('html_sha256')==hashes['html'],'supplied G8 browser hash missing or stale')
 fresh=gdir/'g8-actual-browser.json';br=fresh_layer_browser(html,fresh);require(br['status']=='LAYER_BROWSER_DIRECT_PASS_ONLY' and br['file_direct_open'] is True,'fresh G8 direct browser verification blocked')
 calls=[('g1g6','release_gate_v41.py',[manifests['g1g6']],{'RELEASE_ELIGIBLE'}),('g7','image_gate_v42.py',[manifests['g7']],{'RELEASE_ELIGIBLE'}),('g10','semantic_gate_v51.py',[manifests['g10']],{'RELEASE_ELIGIBLE'})]
 if premium:
  check_browser(br,len(pagehashes))
  # Equivalent unlocked G8/G9 route: actual selected package and candidate replay,
  # independent composition review and exact PDF screens were checked above.
  for k in ('g8','g9'):
   proof={'status':'PREMIUM_STRUCTURE_AND_REVIEW_BINDING_PASS_ONLY','errors':[],'artifact_hashes':hashes,'manifest_sha256':sha(manifests[k]),'browser_sha256':sha(fresh),'composition_review_sha256':sha(review),'scope':'unlocked premium only; no model or reviewer identity certification'};dest=gdir/(k+'.json');save(dest,proof);results[k]={'pass':True,'result':proof,'report_sha256':sha(dest),'script':'apex66_premium_gate.py','script_sha256':sha(HERE/'apex66_premium_gate.py')}
 else:
  calls.extend([('g8','layer_gate_v43.py',[manifests['g8'],'--pptx',ppt,'--html',html,'--browser',fresh],{'STRUCTURE_PASS'}),('g9','composition_gate_v50.py',[manifests['g9'],'--review',review],{'RELEASE_ELIGIBLE'})])
 for key,script,args,accepted in calls:
  report=gdir/(key+'.json');results[key]=run_gate(script,[*args,'--output',report],report,accepted)
  if not results[key]['pass']:errors.append(key+' actual gate failed')
 require({k:sha(v) for k,v in bound.items()}==bound_hashes,'gate inputs changed during verification')
 require({k:sha(v) for k,v in art.items()}==hashes,'final artifacts changed during verification')
 if premium:
  from apex66_premium_gate import digest_json
  require(digest_json(digest_tree(premium_context['candidates']))==binding['g8']['candidate_tree_sha256'] and sha(premium_context['brief'])==binding['g8']['brief_sha256'] and sha(premium_context['selection'])==binding['g8']['selection_sha256'] and sha(premium_context['raw_html'])==binding['g8']['raw_html_sha256'],'premium evidence changed during verification')
 else:require(layer_composition_binding(manifests['g8'],manifests['g9'],ppt,html)==binding,'cross-gate source or scene changed during verification')
 return {'status':'BLOCKED' if errors else 'RELEASE_REVIEW_REQUIRED','errors':errors,'gate_results':results,'bound_input_hashes':bound_hashes,'artifact_hashes':hashes,'review_sha256':sha(review_file),'bundle_sha256':sha(bundle),'limitation':'Actual gate execution and file binding only. Human review record is not independently authenticated; no automatic FINAL certification or export.'}

def main():
 a=argparse.ArgumentParser();a.add_argument('project');a.add_argument('--run',required=True);a.add_argument('--selection');a.add_argument('--gate-bundle');a.add_argument('--report',required=True);x=a.parse_args()
 try:r=advance(x.project,x.run,x.selection,x.gate_bundle)
 except Exception as e:r={'status':'BLOCKED','errors':[str(e)]}
 save(x.report,r);print(r['status']);return 2 if r['status'].startswith('BLOCKED') else 0
if __name__=='__main__':sys.exit(main())

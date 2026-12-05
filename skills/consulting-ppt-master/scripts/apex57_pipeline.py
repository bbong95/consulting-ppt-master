"""V5.7 controlled execution: immutable checkpoints, actual renders and direct baseline gates.
Does not certify expert judgement or provider attestation. No automatic FINAL export.
"""
from __future__ import annotations
import argparse, json, sys, subprocess, tempfile, shutil, os, time
from pathlib import Path
from apex56_integrity import load,save,sha,local,output_text_check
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
 lo=shutil.which('libreoffice') or shutil.which('soffice');require(lo,'real renderer not installed');require(not pdf.exists(),'PDF target exists')
 with tempfile.TemporaryDirectory(prefix='apex57-render-') as t,tempfile.TemporaryDirectory(prefix='apex57-profile-') as prof:
  proc=subprocess.run([lo,'-env:UserInstallation='+Path(prof).as_uri(),'--headless','--convert-to','pdf','--outdir',t,str(ppt)],capture_output=True,text=True,timeout=300);f=Path(t)/(ppt.stem+'.pdf');require(proc.returncode==0 and f.is_file(),'render failed: '+proc.stderr[-1000:]);shutil.copyfile(f,pdf)

def advance(project,root,selection=None,gate_bundle=None):
 root=Path(root).resolve();root.mkdir(parents=True,exist_ok=True);journal=root/'state.json';p,j,brief,b,expected,r,fp=context(project);key=checkpoint_key();toolchain=code_manifest(HERE.parent)
 if journal.exists():
  require(not journal.is_symlink(),'checkpoint journal must not be a symlink');st=load(journal);require(st.get('schema')=='apex57-state-v1' and st.get('inputs')==fp,'source/brief/trace changed: use new run directory');verify_state(journal,st,key,toolchain);check_checkpoint(root,st)
 else:
  require(not any(root.iterdir()),'new run directory must be empty');st={'schema':'apex57-state-v1','inputs':fp,'stage':'NEW','trees':{},'files':{},'history':[],'toolchain':toolchain};save_state(journal,st,key)
 def checkpoint(stage,report=None,tree=None):
  require(stage==STAGES[len(st['history'])],'out-of-order checkpoint transition')
  st['stage']=stage;st['history'].append({'stage':stage,'time_ns':time.time_ns()})
  if report:st['files'][str(report.relative_to(root))]=sha(report)
  if stage in ('PREPARED','CANDIDATES','SELECTED'):
   b=report.with_suffix('.v55.json');require(b.is_file(),'baseline report missing at checkpoint');st['files'][str(b.relative_to(root))]=sha(b)
  if tree:st['trees'][str(tree.relative_to(root))]=digest_tree(tree)
  require(code_manifest(HERE.parent)==toolchain,'execution package changed during run');require(context(project)[-1]==fp,'project or source changed during execution');save_state(journal,st,key)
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
  st['selection_sha256']=selection_hash;checkpoint('SELECTED',report,root/'selected')
 ppt=root/'selected/selected_REVIEW_ONLY.pptx';html=root/'selected/selected_REVIEW_ONLY_ux.html';pdf=root/'actual.pdf'
 if st['stage']=='SELECTED':
  require(ppt.is_file() and html.is_file(),'selected artifacts missing');render_pdf(ppt,pdf)
  from apex56_visual_qa import scan
  from apex56_browser_qa import inspect
  output=output_text_check(ppt,pdf,expected);visual=scan(pdf,root/'screens');browser=inspect(html,expected);baseline=run_gate('premium_v55.py',['audit',ppt,'--brief',brief,'--html',html,'--report',root/'premium-audit.json'],root/'premium-audit.json',{'VISUAL_STRUCTURE_PASS_INTERNAL_ONLY'})
  errors=output['errors']+browser['errors']+list(map(str,visual['critical']))
  if not baseline['pass'] or baseline.get('result',{}).get('model_unverified_slides'):errors.append('premium audit or verified model record failed')
  report=root/'screen.json';rr={'status':'BLOCKED' if errors else 'SCREENED_REVIEW_REQUIRED','errors':errors,'output':output,'visual':visual,'browser':browser,'premium':baseline,'artifacts':{k:sha(v) for k,v in [('pptx',ppt),('html',html),('pdf',pdf)]}};save(report,rr)
  from apex57_review import workorder
  save(root/'visual-review-workorder.json',workorder(rr))
  if errors:return rr
  st['files']['actual.pdf']=sha(pdf);st['files']['premium-audit.json']=sha(root/'premium-audit.json');st['files']['visual-review-workorder.json']=sha(root/'visual-review-workorder.json');checkpoint('SCREENED',report,root/'screens')
 if st['stage']=='SCREENED':
  if not gate_bundle:return {'status':'AWAITING_BOUND_G1_G10_AND_SPECIALIST_REVIEW','screen':str(root/'screen.json'),'artifact_hashes':{k:sha(v) for k,v in [('pptx',ppt),('html',html),('pdf',pdf)]},'resume_enabled':bool(key)}
  rr=release_checks(Path(gate_bundle),root,ppt,html,pdf,load(root/'screen.json'));check_checkpoint(root,st);report=root/'release-review.json';save(report,rr)
  if rr['status']=='BLOCKED':return rr
  checkpoint('RELEASE_REVIEW_REQUIRED',report,root/'gates');return rr
 return load(root/'release-review.json')

def release_checks(bundle,root,ppt,html,pdf,screen):
 bundle=bundle.resolve();base=bundle.parent;m=load(bundle);art={'pptx':ppt,'html':html,'pdf':pdf};hashes={k:sha(v) for k,v in art.items()};require(m.get('artifact_hashes')==hashes==screen.get('artifacts'),'stale final artifact bindings');require(not screen['errors'],'screen errors');gdir=root/'gates';require(not gdir.exists(),'gate directory already exists; restart verification in new run');gdir.mkdir();results={};errors=[]
 # All gates use the actual baseline scripts, never just a supplied PASS string.
 manifests={k:local(base,m['manifests'][k]) for k in ('g1g6','g7','g8','g9','g10')}
 g=load(manifests['g1g6']);
 for k,v in art.items():bound_artifact(manifests['g1g6'].parent,g['artifacts'][k],v)
 g=load(manifests['g7']);
 for k in ('pptx','html'):bound_artifact(manifests['g7'].parent,g[k],art[k])
 g=load(manifests['g10']);
 for k,v in art.items():bound_artifact(manifests['g10'].parent,g['artifacts'][k],v)
 # G8/G9 are legacy schema-bound; explicit source/scene inputs are required rather than inferred.
 browser=local(base,m['g8_browser']);review=local(base,m['g9_review']);review_file=local(base,m['specialist_review']);rv=load(review_file);from apex57_review import verify;vr=verify(screen,rv);require(not vr['errors'],'specialist review incomplete: '+str(vr['errors']))
 for k in ('g8','g9'):
  require(m.get('manifest_bindings',{}).get(k)==sha(manifests[k]),'legacy manifest not bound: '+k)
 calls=[('g1g6','release_gate_v41.py',[manifests['g1g6']],{'RELEASE_ELIGIBLE'}),('g7','image_gate_v42.py',[manifests['g7']],{'RELEASE_ELIGIBLE'}),('g8','layer_gate_v43.py',[manifests['g8'],'--pptx',ppt,'--html',html,'--browser',browser],{'STRUCTURE_PASS'}),('g9','composition_gate_v50.py',[manifests['g9'],'--review',review],{'RELEASE_ELIGIBLE'}),('g10','semantic_gate_v51.py',[manifests['g10']],{'RELEASE_ELIGIBLE'})]
 for key,script,args,accepted in calls:
  report=gdir/(key+'.json');results[key]=run_gate(script,[*args,'--output',report],report,accepted)
  if not results[key]['pass']:errors.append(key+' actual gate failed')
 return {'status':'BLOCKED' if errors else 'RELEASE_REVIEW_REQUIRED','errors':errors,'gate_results':results,'artifact_hashes':hashes,'review_sha256':sha(review_file),'bundle_sha256':sha(bundle),'limitation':'Actual gate execution and file binding only. Human review record is not independently authenticated; no automatic FINAL certification or export.'}

def main():
 a=argparse.ArgumentParser();a.add_argument('project');a.add_argument('--run',required=True);a.add_argument('--selection');a.add_argument('--gate-bundle');a.add_argument('--report',required=True);x=a.parse_args()
 try:r=advance(x.project,x.run,x.selection,x.gate_bundle)
 except Exception as e:r={'status':'BLOCKED','errors':[str(e)]}
 save(x.report,r);print(r['status']);return 2 if r['status'].startswith('BLOCKED') else 0
if __name__=='__main__':sys.exit(main())

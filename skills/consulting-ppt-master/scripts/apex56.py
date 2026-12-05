"""V5.6 execution foundation. Existing V5.5 production and gates remain mandatory.
No automatic final release when external tools or expert review are absent.
"""
from __future__ import annotations
import argparse,json,sys,subprocess,tempfile,shutil,os
from pathlib import Path
from apex56_integrity import inventory,trace_check,copy_check,output_text_check,load,save,sha,local,norm
from apex_platform import find_libreoffice
from apex56_uxui import augment
HERE=Path(__file__).resolve().parent

def call(script,args):
 p=HERE/script
 if not p.is_file():raise ValueError('required baseline engine missing: '+script)
 r=subprocess.run([sys.executable,str(p),*map(str,args)],capture_output=True,text=True,timeout=900)
 return {'script':script,'returncode':r.returncode,'stdout':r.stdout[-3000:],'stderr':r.stderr[-3000:]}
def validated_brief(project):
 p=Path(project).resolve();j=load(p);root=p.parent;brief=local(root,j['brief']);b=load(brief);count=len(b.get('slides',[]));inv=inventory(root,j['sources']);trace=trace_check(inv,load(local(root,j['trace'])),count);errors=list(trace['errors']);copy=[];expected=[]
 if not count:errors.append('brief has no slides')
 declared={(x.get('slide'),x.get('field')):x for x in j.get('copy',[])}
 if len(declared)!=len(j.get('copy',[])):errors.append('duplicate copy field')
 for i,s in enumerate(b.get('slides',[]),1):
  fields={'title':s.get('title',''),'conclusion':s.get('conclusion','')}
  for k,it in enumerate(s.get('items',[]),1):
   for a in ('title','detail'):
    if it.get(a):fields[f'items.{k}.{a}']=it[a]
  from apex65_provenance import field_roles
  expected.append(list(field_roles(s)[0].values()))
  for field,v in fields.items():
   d=declared.get((i,field))
   if not d or norm(d.get('after',''))!=norm(v):errors.append(f'S{i} {field}: missing copy record bound to brief');continue
   r=copy_check(d.get('before'),d.get('after'),d.get('protected',[]),d.get('derived_numbers',False));copy.append(dict(slide=i,field=field,**r));errors.extend(f'S{i} {field}: {e}' for e in r['errors'])
   if not d.get('semantic_review') or d.get('review_status')!='ACCEPT':errors.append(f'S{i} {field}: independent meaning/modality review missing')
 # A supplied trace can describe exclusions, not independently prove that exclusions are correct.
 for e in b.get('evidence',[]):
  f=(brief.parent/e.get('file','')).resolve()
  if not any(f==(root/x['path']).resolve() for x in inv['sources']):errors.append('brief evidence outside source inventory: '+str(e.get('file')))
 from apex65_provenance import source_copy_binding
 binding=source_copy_binding(b,inv,load(local(root,j['trace'])),j.get('copy',[]),root,brief.parent);errors.extend(binding['errors'])
 return p,j,brief,b,expected,{'binding':binding,'status':'BLOCKED' if errors else 'SOURCE_COPY_SCREEN_PASS_ONLY','errors':errors,'inventory':inv,'trace':trace,'copy':copy,'project_sha256':sha(p),'brief_sha256':sha(brief),'trace_sha256':sha(local(root,j['trace']))}

def prepare(project,report):
 p,j,brief,b,expected,r=validated_brief(project);save(report,r)
 if r['errors']:return r
 baseline=Path(report).with_suffix('.v55.json');
 if baseline.exists():raise ValueError('stale baseline report')
 r['baseline_call']=call('premium_v55.py',['prepare',brief,'--report',baseline]);r['baseline']=load(baseline) if baseline.is_file() else None;r['status']='AWAITING_HOST_ASSETS_OR_BUILD' if r['baseline'] and r['baseline'].get('status') in ('WAITING_FOR_ACTUAL_IMAGE_GENERATION','INTERNAL_BUILD_ALLOWED') else 'BLOCKED';save(report,r);return r

def build(project,out,report):
 p,j,brief,b,expected,r=validated_brief(project);save(report,r)
 if r['errors']:return r
 out=Path(out).resolve();base=Path(report).with_suffix('.v55.json');
 if out.exists() or base.exists():raise ValueError('stale output or baseline report')
 r['baseline_call']=call('premium_v55.py',['build',brief,'--out',out,'--report',base]);r['baseline']=load(base) if base.is_file() else {};r['status']='INTERNAL_CANDIDATES_READY' if r['baseline_call']['returncode']==0 and r['baseline'].get('status')=='INTERNAL_CANDIDATES_READY' and out.is_dir() else 'BLOCKED';save(report,r);return r

def select(project,candidates,selection,out,report):
 p,j,brief,b,expected,r=validated_brief(project);save(report,r)
 if r['errors']:return r
 out=Path(out).resolve();base=Path(report).with_suffix('.v55.json');
 if out.exists() or base.exists():raise ValueError('stale output or baseline report')
 r['baseline_call']=call('premium_v55.py',['select',brief,candidates,selection,'--out',out,'--report',base]);r['baseline']=load(base) if base.is_file() else {};r['status']='BLOCKED'
 if r['baseline_call']['returncode']==0 and r['baseline'].get('status')=='REVIEW_ONLY_PENDING_FINAL_CRITIQUE_AND_G1_G10' and (out/'selected_REVIEW_ONLY.html').is_file() and (out/'selected_REVIEW_ONLY.pptx').is_file():
  r['chrome']=augment(out/'selected_REVIEW_ONLY.html',out/'selected_REVIEW_ONLY_ux.html');r['status']='REVIEW_ONLY_PENDING_FINAL_VERIFICATION'
 save(report,r);return r

def final_screen(project,ppt,html,report,release_manifest=None):
 p,j,brief,b,expected,r=validated_brief(project);r['status']='BLOCKED';save(report,r)
 if r['errors']:return r
 ppt=Path(ppt).resolve();html=Path(html).resolve();report=Path(report).resolve();report.parent.mkdir(parents=True,exist_ok=True)
 from apex65_provenance import safe_render_input
 safe_render_input(ppt)
 # Always regenerate PDF from exact current PPTX, not supplied arbitrary evidence.
 with tempfile.TemporaryDirectory(prefix='apex56-render-') as t:
  t=Path(t);lo=find_libreoffice()
  if not lo:raise ValueError('LibreOffice required for actual render')
  with tempfile.TemporaryDirectory(prefix='apex56-profile-') as prof:
   rr=subprocess.run([lo,'-env:UserInstallation='+Path(prof).as_uri(),'--headless','--convert-to','pdf','--outdir',str(t),str(ppt)],capture_output=True,text=True,timeout=240)
  pdf=t/(ppt.stem+'.pdf')
  if rr.returncode or not pdf.is_file():raise ValueError('actual PDF render failed')
  output_pdf=report.parent/(report.stem+'_actual.pdf');shutil.copyfile(pdf,output_pdf)
  r['output']=output_text_check(ppt,output_pdf,expected);r['actual_pdf']=str(output_pdf)
  from apex56_visual_qa import scan
  r['visual']=scan(output_pdf,report.parent/(report.stem+'_renders'));r['errors'].extend(str(x) for x in r['visual']['critical'])
 from apex56_browser_qa import inspect
 r['browser']=inspect(html,expected);r['errors'].extend(r['output']['errors']+r['browser']['errors']);r['premium_call']=call('premium_v55.py',['audit',ppt,'--brief',brief,'--html',html,'--report',report.with_suffix('.v55.json')]);r['premium_result']=load(report.with_suffix('.v55.json')) if report.with_suffix('.v55.json').is_file() else None
 if r['premium_call']['returncode']!=0 or not r['premium_result'] or r['premium_result'].get('model_unverified_slides'):r['errors'].append('premium actual audit or confirmed model record missing')
 if release_manifest:
  rm=Path(release_manifest).resolve();m=load(rm);a=m.get('artifacts',{})
  for k,path in [('pptx',ppt),('html',html),('pdf',output_pdf)]:
   if a.get(k,{}).get('sha256')!=sha(path):r['errors'].append('release evidence not bound to actual '+k)
  r['release_call']=call('release_gate_v41.py',[rm,'--output',report.with_suffix('.g1g6.json')]);
  if r['release_call']['returncode']!=0:r['errors'].append('baseline release gate blocked')
 else:r['errors'].append('baseline release manifest absent; use the actual rendered PDF and hashes for separate G1–G10 review')
 # Remaining G7–G10 and independent actual specialist visual review not replaced by this screen.
 r['status']='BLOCKED' if r['errors'] else 'REVIEW_ONLY_G7_G10_AND_EXPERT_REVIEW_REQUIRED';r['limitations']='This incremental controller does not issue FINAL. Run remaining G7–G10 directly, actual specialist review, template and Office tests as applicable. No output delivery if any mandatory check remains.';save(report,r);return r

def main():
 a=argparse.ArgumentParser();s=a.add_subparsers(dest='cmd',required=True)
 for name in ('prepare','build','select','verify'):
  q=s.add_parser(name);q.add_argument('project');q.add_argument('--report',required=True)
  if name in ('build','select'):q.add_argument('--out',required=True)
  if name=='select':q.add_argument('--candidates',required=True);q.add_argument('--selection',required=True)
  if name=='verify':q.add_argument('--pptx',required=True);q.add_argument('--html',required=True);q.add_argument('--release-manifest')
 q=s.add_parser('inventory');q.add_argument('root');q.add_argument('files',nargs='+');q.add_argument('--report',required=True)
 q=s.add_parser('copy-check');q.add_argument('input');q.add_argument('--report',required=True)
 x=a.parse_args()
 if x.cmd=='inventory':
  r=inventory(Path(x.root),x.files);r['status']='BLOCKED' if r['blockers'] else 'INVENTORY_READY';save(x.report,r);return 2 if r['blockers'] else 0
 if x.cmd=='copy-check':
  d=load(x.input);r=copy_check(d['before'],d['after'],d.get('protected',[]),d.get('derived_numbers',False));save(x.report,r);return 2 if r['errors'] else 0
 try:r=prepare(x.project,x.report) if x.cmd=='prepare' else build(x.project,x.out,x.report) if x.cmd=='build' else select(x.project,x.candidates,x.selection,x.out,x.report) if x.cmd=='select' else final_screen(x.project,x.pptx,x.html,x.report,x.release_manifest)
 except Exception as e:r={'status':'BLOCKED','errors':[str(e)]};save(x.report,r)
 print(r['status']);return 2 if r['status']=='BLOCKED' else 0
if __name__=='__main__':sys.exit(main())

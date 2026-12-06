"""Executable regression inventory and real artifact screening for the V7.0.0 release.
All baseline test files must exist, run and pass for regression completeness. No paid
API calls, no automatic final approval, no private documents or fonts in release logs.
"""
import argparse, ast, collections, json, os, re, subprocess, sys, time
from pathlib import Path
from apex56_integrity import load, save, sha, output_text_check
HERE=Path(__file__).resolve().parent
REQUIRED_SUITES=('test_art_workorder_v54','test_composition_gate_v50','test_image_gate_v42','test_layer_gate_v43','test_premium_v55','test_refine_v53','test_refine_v54','test_release_gate_v41','test_universal_v51','test_universal_v52','test_apex56','test_apex56_scene','test_apex57','test_apex58','test_apex59','test_apex60','test_apex61','test_apex62','test_apex63','test_apex64','test_apex65','test_apex66','test_apex67','test_apex68','test_apex69','test_apex70','test_apex71','test_apex72','test_apex73','test_apex74','test_apex75','test_apex76','test_apex77','test_apex78','test_apex79','test_apex80','test_apex81','test_apex82','test_apex83','test_apex84','test_apex85','test_apex86','test_apex87','test_apex88','test_apex89','test_apex90','test_apex91','test_apex92','test_apex93','test_apex94','test_apex95','test_apex96','test_apex97','test_apex98','test_apex99','test_apex100','test_apex101','test_apex102')

def run_tests(out):
    out=Path(out).resolve();out.mkdir(parents=True,exist_ok=False);rows=[];errors=[]
    for f in sorted(HERE.glob('*.py')):
        try:ast.parse(f.read_text(encoding='utf-8'),filename=f.name)
        except Exception as e:errors.append(f.name+': '+str(e))
    discovered={p.stem for p in HERE.glob('test_*.py')};all_names=sorted(discovered|set(REQUIRED_SUITES));env={k:v for k,v in os.environ.items() if k not in ('OPENAI_API_KEY','GEMINI_API_KEY','GOOGLE_API_KEY','ANTHROPIC_API_KEY','APEX_CHECKPOINT_KEY')};env['PYTHONDONTWRITEBYTECODE']='1'
    for name in all_names:
        f=HERE/(name+'.py')
        if not f.is_file():rows.append({'suite':name,'status':'NOT_AVAILABLE'});continue
        start=time.monotonic();log=out/(name+'.log')
        try:
            p=subprocess.run([sys.executable,'-m','unittest','-v',name],cwd=HERE,env=env,stdout=subprocess.PIPE,stderr=subprocess.STDOUT,timeout=600)
            log.write_bytes(p.stdout);txt=p.stdout.decode('utf-8',errors='replace');m=re.search(r'^Ran (\d+) tests? in ',txt,re.M);count=int(m.group(1)) if m else 0;sk=re.search(r'\bskipped=(\d+)',txt);skipped=int(sk.group(1)) if sk else 0
            status='PASS' if p.returncode==0 and count>0 and not skipped and re.search(r'^OK(?:\s|$)',txt,re.M) else 'FAIL_OR_INCOMPLETE'
            rows.append({'suite':name,'status':status,'tests_run':count,'skipped':skipped,'returncode':p.returncode,'script_sha256':sha(f),'log_sha256':sha(log),'elapsed_seconds':round(time.monotonic()-start,3)})
        except subprocess.TimeoutExpired:rows.append({'suite':name,'status':'TIMEOUT'});errors.append(name+' exceeded test timeout')
    r={'status':'REGRESSION_SUITE_PASS_ONLY' if not errors and all(x['status']=='PASS' for x in rows) else 'BLOCKED_INCOMPLETE_REGRESSION','suites':rows,'errors':errors,'required_suites':len(REQUIRED_SUITES),'executed_suites':sum(x.get('tests_run',0)>0 for x in rows),'passed_tests':sum(x.get('tests_run',0) for x in rows if x['status']=='PASS'),'release_eligible':False,'limits':'A passing negative-path test can confirm a blocker; it does not certify that the blocked capability works. Live API, native Office, file://, all visual reviews and actual G1-G10 acceptance remain independently required.'};save(out/'regression.json',r);return r

def reference_render(out):
    from test_apex58 import pattern_fixture,CATALOG
    from apex58_patterns import compile_deck
    from apex56_scene import render
    from apex57_pipeline import render_pdf
    from apex56_browser_qa import inspect
    from apex56_visual_qa import scan
    from apex59_scene_contract import audit
    out=Path(out).resolve();out.mkdir(parents=True,exist_ok=False);spec=out/'scene.json';scene=compile_deck({'schema':'apex-pattern-brief-v1','slides':[pattern_fixture(k) for k in CATALOG]},out);save(spec,scene);root=out/'render';rr=render(spec,root);ppt=root/'scene_REVIEW_ONLY.pptx';html=root/'scene_REVIEW_ONLY_ux.html';pdf=root/'actual.pdf';render_pdf(ppt,pdf);exp=[[e['text'] for e in s['elements'] if e.get('text')] for s in scene['slides']];text=output_text_check(ppt,pdf,exp);struct=audit(spec,ppt,html);browser=inspect(html,exp,content_only=True);file=inspect(html,exp,content_only=False);visual=scan(pdf,root/'visual');errors=struct['errors']+text['errors']+browser['errors']+list(map(str,visual['critical']));font_mismatches=[{'slide':x['slide'],'fonts':x['fonts']} for x in visual['pages'] if not x['fonts'] or any(not f.startswith('Pretendard') for f in x['fonts'])];errors+=['actual PDF font mismatch on slide '+str(x['slide']) for x in font_mismatches];save(out/'detail.json',{'structure':struct,'text':text,'browser_content':browser,'browser_file':file,'visual':visual});result={'status':'BLOCKED' if errors else 'REVIEW_REQUIRED','pattern_count':len(scene['slides']),'actual_render_pages':len(visual['pages']),'structure_errors':len(struct['errors']),'text_errors':len(text['errors']),'browser_content_errors':len(browser['errors']),'browser_file_status':file['status'],'external_requests':len(browser['external_requests']),'js_errors':len(browser['js_errors']),'critical_render_risks':len(visual['critical']),'font_mismatches':font_mismatches,'warnings':dict(collections.Counter(x['type'] for x in visual['warnings'])),'errors':errors,'release_eligible':False,'limits':'Synthetic input library only, not all real documents or independent visual acceptance.'};save(out/'summary.json',result);return result

if __name__=='__main__':
    a=argparse.ArgumentParser(description=__doc__);a.add_argument('--out',required=True);a.add_argument('--reference-render',action='store_true');a.add_argument('--reference-only',action='store_true');x=a.parse_args()
    if x.reference_only:
        r={'status':'REFERENCE_ONLY','release_eligible':False};Path(x.out).mkdir(parents=True,exist_ok=False)
    else:r=run_tests(x.out)
    if x.reference_render or x.reference_only:
        try:r['reference']=reference_render(Path(x.out)/'reference')
        except Exception as e:r['reference']={'status':'BLOCKED','errors':[str(e)],'release_eligible':False}
        save(Path(x.out)/'summary.json',r)
    print(json.dumps(r,ensure_ascii=False));raise SystemExit(0 if r['status']=='REGRESSION_SUITE_PASS_ONLY' and not (x.reference_render or x.reference_only) else 2)

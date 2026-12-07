"""Isolated unittest execution; no-test and skipped results cannot certify a suite."""
import argparse, concurrent.futures, hashlib, json, os, platform, subprocess, sys, time, unittest
from pathlib import Path
ROOT = Path(__file__).resolve().parents[1]
SCRIPTS = ROOT / 'skills/consulting-ppt-master/scripts'
NATIVE_TESTS = {f'test_apex78.WindowsOfficeComTests.{name}' for name in (
    'test_18_real_powerpoint_com_animations_pdf_and_lo_parity',
    'test_19_real_excel_com_recalculation_and_formula_error_detection',
    'test_20_real_ci_template_protection_end_to_end',
    'test_21_powerpoint_com_auto_discovery_editable_only')}

def child(module, target):
    sys.path.insert(0, str(SCRIPTS))
    suite = unittest.defaultTestLoader.loadTestsFromName(module)
    result = unittest.TextTestRunner(verbosity=2).run(suite)
    record = {'tests_run':result.testsRun, 'successful':result.wasSuccessful(),
              'skipped':[{'id':t.id(), 'reason':reason} for t, reason in result.skipped],
              'failures':len(result.failures), 'errors':len(result.errors),
              'unexpected_successes':len(result.unexpectedSuccesses)}
    target.write_text(json.dumps(record,indent=2)+'\n',encoding='utf-8')
    return 0 if result.wasSuccessful() else 1

def classify(record, rc, host):
    if not isinstance(record, dict): return 'ERROR'
    if rc != 0 or not record.get('successful'): return 'FAIL'
    n = record.get('tests_run'); skipped = record.get('skipped')
    if not isinstance(n,int) or not isinstance(skipped,list) or n <= 0 or len(skipped) >= n: return 'NO_TESTS'
    if skipped:
        known = host != 'Windows' and all(isinstance(s,dict) and s.get('id') in NATIVE_TESTS and s.get('reason') == 'native Windows Office host required' for s in skipped)
        return 'HOST_BLOCKED' if known else 'INCOMPLETE'
    return 'PASS'

def run_one(path, out, timeout):
    start = time.monotonic(); result_file = out / (path.stem + '.result.json')
    result_file.unlink(missing_ok=True); record = None; rc = None
    try:
        env = {k:v for k,v in os.environ.items() if not k.endswith(('_API_KEY','_TOKEN')) and k != 'APEX_CHECKPOINT_KEY'}
        proc = subprocess.run([sys.executable, str(Path(__file__).resolve()), '--child', path.stem, '--result-file', str(result_file)], cwd=SCRIPTS, stdout=subprocess.PIPE, stderr=subprocess.STDOUT, timeout=timeout, env=env)
        data,rc = proc.stdout,proc.returncode
        try: record=json.loads(result_file.read_text(encoding='utf-8'))
        except (OSError,ValueError): pass
        status = classify(record,rc,platform.system())
    except subprocess.TimeoutExpired as exc:
        data = exc.stdout or b''; status = 'TIMEOUT'
    except OSError as exc:
        data = str(exc).encode(); status = 'ERROR'
    log = out / (path.stem + '.log'); log.write_bytes(data)
    return {'suite':path.stem,'status':status,'exit_code':rc,'seconds':round(time.monotonic()-start,2),'source_sha256':hashlib.sha256(path.read_bytes()).hexdigest(),'log_sha256':hashlib.sha256(data).hexdigest(),'log':log.name,'test_result':record}

def main():
    p=argparse.ArgumentParser(); p.add_argument('--out',type=Path); p.add_argument('--timeout',type=int,default=180); p.add_argument('--jobs',type=int,default=1); p.add_argument('--scope',choices=['full','portable'],default='full'); p.add_argument('--child'); p.add_argument('--result-file',type=Path); a=p.parse_args()
    if a.child:
        if not a.result_file or not a.child.startswith('test_') or not a.child.isidentifier(): p.error('invalid child invocation')
        return child(a.child,a.result_file)
    if not a.out or a.timeout<1 or a.jobs<1: p.error('output and positive timeout/jobs required')
    paths=sorted(SCRIPTS.glob('test_*.py'))
    if not paths: p.error('no tests discovered')
    out=a.out.resolve(); out.mkdir(parents=True,exist_ok=True); results=[]
    with concurrent.futures.ThreadPoolExecutor(max_workers=a.jobs) as pool:
        fs=[pool.submit(run_one,path,out,a.timeout) for path in paths]
        for f in concurrent.futures.as_completed(fs):
            row=f.result(); results.append(row); print(row['suite'],row['status'],flush=True)
    results.sort(key=lambda x:x['suite'])
    counts={s:sum(r['status']==s for r in results) for s in ('PASS','HOST_BLOCKED','INCOMPLETE','NO_TESTS','FAIL','TIMEOUT','ERROR')}
    full=counts['PASS']==len(paths); portable=counts['PASS']+counts['HOST_BLOCKED']==len(paths)
    report={'platform':platform.platform(),'python':sys.version,'scope':a.scope,'discovered':len(paths),'counts':counts,'results':results,'status':'PASS' if full else 'PORTABLE_PASS_ONLY' if portable else 'BLOCKED','full_regression_pass':full,'formal_release_eligible':False}
    (out/'summary.json').write_text(json.dumps(report,indent=2)+'\n',encoding='utf-8')
    return 0 if full or (portable and a.scope=='portable') else 2
if __name__=='__main__': raise SystemExit(main())

"""Discover all top-level suites, run in isolated processes, retain evidence."""
import argparse, hashlib, json, os, platform, re, subprocess, sys, time
from pathlib import Path
ROOT = Path(__file__).resolve().parents[1]
SCRIPTS = ROOT / 'skills/consulting-ppt-master/scripts'

def main():
    p = argparse.ArgumentParser(); p.add_argument('--out', required=True, type=Path); p.add_argument('--timeout', type=int, default=300); args = p.parse_args()
    if args.timeout < 1: p.error('timeout must be positive')
    suites = sorted(SCRIPTS.glob('test_*.py'))
    if not suites: raise SystemExit('No suites discovered')
    dest = args.out.resolve(); dest.mkdir(parents=True, exist_ok=True)
    env = {k:v for k,v in os.environ.items() if k not in {'OPENAI_API_KEY','GOOGLE_API_KEY','GEMINI_API_KEY','ANTHROPIC_API_KEY','APEX_CHECKPOINT_KEY'}}
    env.update(PYTHONDONTWRITEBYTECODE='1', PYTHONUTF8='1')
    rows = []
    for suite in suites:
        start = time.monotonic()
        try:
            r = subprocess.run([sys.executable,'-m','unittest','-v',suite.stem],cwd=SCRIPTS,env=env,stdout=subprocess.PIPE,stderr=subprocess.STDOUT,timeout=args.timeout)
            data,code,status = r.stdout,r.returncode,'PASS' if r.returncode==0 else 'FAIL'
        except subprocess.TimeoutExpired as e:
            data,code,status = (e.stdout or b'')+b'\nTIMEOUT\n',None,'TIMEOUT'
        m = re.findall(rb'^Ran (\d+) tests? in ',data,re.M); count = int(m[-1]) if m else None
        if status=='PASS' and not count: status='FAIL_NO_TESTS'
        name=suite.stem+'.log'; (dest/name).write_bytes(data)
        rows.append({'suite':suite.stem,'status':status,'exit_code':code,'reported_tests':count,'seconds':round(time.monotonic()-start,3),'log':name,'log_sha256':hashlib.sha256(data).hexdigest(),'source_sha256':hashlib.sha256(suite.read_bytes()).hexdigest()})
        print(suite.stem,status,flush=True)
    counts={s:sum(r['status']==s for r in rows) for s in ('PASS','FAIL','TIMEOUT','FAIL_NO_TESTS')}
    report={'schema':'apex-regression-v1','platform':platform.platform(),'python':sys.version,'suite_count':len(suites),'counts':counts,'results':rows,'certification':False}
    (dest/'regression.json').write_text(json.dumps(report,indent=2)+'\n',encoding='utf-8')
    return 0 if counts['PASS']==len(suites) else 2
if __name__=='__main__': raise SystemExit(main())

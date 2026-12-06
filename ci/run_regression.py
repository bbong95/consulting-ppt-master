"""Discover every unittest module; isolate failures and preserve per-suite logs."""
import argparse, concurrent.futures, hashlib, json, os, platform, subprocess, sys, time
from pathlib import Path
ROOT = Path(__file__).resolve().parents[1]
SCRIPTS = ROOT / 'skills/consulting-ppt-master/scripts'

def run_one(path, out, timeout):
    start = time.monotonic()
    try:
        proc = subprocess.run([sys.executable, '-m', 'unittest', '-v', path.stem], cwd=SCRIPTS, stdout=subprocess.PIPE, stderr=subprocess.STDOUT, timeout=timeout)
        data = proc.stdout
        status = 'PASS' if proc.returncode == 0 else 'FAIL'
        rc = proc.returncode
    except subprocess.TimeoutExpired as exc:
        data = exc.stdout or b''
        status, rc = 'TIMEOUT', None
    except OSError as exc:
        data = str(exc).encode()
        status, rc = 'ERROR', None
    log = out / (path.stem + '.log')
    log.write_bytes(data)
    return {'suite':path.stem, 'status':status, 'exit_code':rc, 'seconds':round(time.monotonic()-start,2), 'source_sha256':hashlib.sha256(path.read_bytes()).hexdigest(), 'log_sha256':hashlib.sha256(data).hexdigest(), 'log':log.name}

def main():
    p=argparse.ArgumentParser(); p.add_argument('--out',type=Path,required=True); p.add_argument('--timeout',type=int,default=180); p.add_argument('--jobs',type=int,default=1); a=p.parse_args()
    if a.timeout<1 or a.jobs<1: p.error('positive timeout and jobs required')
    paths=sorted(SCRIPTS.glob('test_*.py'))
    if not paths: p.error('no tests discovered')
    out=a.out.resolve(); out.mkdir(parents=True,exist_ok=True)
    results=[]
    with concurrent.futures.ThreadPoolExecutor(max_workers=a.jobs) as pool:
        fs=[pool.submit(run_one,path,out,a.timeout) for path in paths]
        for f in concurrent.futures.as_completed(fs):
            row=f.result(); results.append(row); print(row['suite'],row['status'],flush=True)
    results.sort(key=lambda x:x['suite'])
    counts={s:sum(r['status']==s for r in results) for s in ('PASS','FAIL','TIMEOUT','ERROR')}
    report={'platform':platform.platform(),'python':sys.version,'discovered':len(paths),'counts':counts,'results':results,'status':'PASS' if counts['PASS']==len(paths) else 'BLOCKED'}
    (out/'summary.json').write_text(json.dumps(report,indent=2)+'\n',encoding='utf-8')
    return 0 if report['status']=='PASS' else 2
if __name__=='__main__': raise SystemExit(main())

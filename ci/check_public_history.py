"""Read-only reachable Git object audit. Outputs aggregate counts, never secret values.
A completed scan is not rights approval, proof of no leaked secrets, or publication approval.
"""
from pathlib import Path
import argparse, json, re, subprocess
SECRET = re.compile(rb'(?:sk-(?:proj-)?[A-Za-z0-9_-]{24,}|gh[pousr]_[A-Za-z0-9]{30,}|github_pat_[A-Za-z0-9_]{30,}|AKIA[A-Z0-9]{16}|-----BEGIN (?:RSA |EC |OPENSSH )?PRIVATE KEY-----)')
EMAIL = re.compile(rb'\b[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}\b')

def git(root, *args, data=None):
    return subprocess.check_output(['git','-C',str(root),*args],input=data,stderr=subprocess.PIPE)

def audit(root,max_bytes=8_000_000):
    root=Path(root).resolve()
    if not isinstance(max_bytes,int) or max_bytes<1: raise ValueError('invalid object limit')
    shallow=git(root,'rev-parse','--is-shallow-repository').strip()==b'true'
    head=git(root,'rev-parse','HEAD').decode('ascii').strip()
    ids=sorted(set(git(root,'rev-list','--objects','--all','HEAD','--no-object-names').splitlines()))
    if not ids: raise ValueError('no reachable objects')
    rows=git(root,'cat-file','--batch-check=%(objectname) %(objecttype) %(objectsize)',data=b'\n'.join(ids)+b'\n').splitlines()
    counts={k:0 for k in ('objects','scanned_text','binary_review','oversize_unscanned','secret_candidate_objects','email_candidate_objects','tree_objects','unreadable')}
    counts['objects']=len(ids)
    if len(rows)!=len(ids): raise ValueError('object inventory mismatch')
    with subprocess.Popen(['git','-C',str(root),'cat-file','--batch'],stdin=subprocess.PIPE,stdout=subprocess.PIPE,stderr=subprocess.DEVNULL) as proc:
        try:
            for row in rows:
                parts=row.split()
                if len(parts)!=3 or not parts[2].isdigit(): counts['unreadable']+=1; continue
                oid,kind,size=parts[0],parts[1],int(parts[2])
                if kind==b'tree': counts['tree_objects']+=1;continue
                if size>max_bytes: counts['oversize_unscanned']+=1;continue
                proc.stdin.write(oid+b'\n');proc.stdin.flush()
                header=proc.stdout.readline().split()
                if header!=parts: raise ValueError('object header mismatch')
                payload=proc.stdout.read(size)
                if len(payload)!=size or proc.stdout.read(1)!=b'\n': raise ValueError('truncated object')
                counts['secret_candidate_objects']+=bool(SECRET.search(payload))
                counts['email_candidate_objects']+=bool(EMAIL.search(payload))
                try: payload.decode('utf-8'); binary=b'\0' in payload
                except UnicodeDecodeError: binary=True
                counts['binary_review' if binary else 'scanned_text']+=1
        finally:
            proc.stdin.close()
            if proc.wait(timeout=10)!=0: raise ValueError('git object reader failed')
    blocked=shallow or any(counts[k] for k in ('secret_candidate_objects','oversize_unscanned','unreadable'))
    return {'schema':'apex-public-history-scan-v1','head':head,'shallow':shallow,'counts':counts,'status':'REVIEW_BLOCKED' if blocked else 'SCAN_COMPLETE_REVIEW_REQUIRED','formal_public_release_eligible':False,'limits':'Reachable local refs and HEAD only. No removed/unfetched refs, provider caches, compressed payload decoding, legal or independent review. Email/secret patterns may be benign fixtures. All binaries and rights require manual review.'}

def main():
    p=argparse.ArgumentParser();p.add_argument('--repo',type=Path,default=Path('.'));p.add_argument('--out',type=Path,required=True);p.add_argument('--max-bytes',type=int,default=8_000_000);a=p.parse_args()
    try: report=audit(a.repo,a.max_bytes)
    except (OSError,ValueError,subprocess.SubprocessError):
        report={'schema':'apex-public-history-scan-v1','status':'REVIEW_BLOCKED','error':'git inventory or object scan failed','formal_public_release_eligible':False}
    a.out.parent.mkdir(parents=True,exist_ok=True);a.out.write_text(json.dumps(report,indent=2)+'\n',encoding='utf-8');print(json.dumps(report,indent=2));return 2 if report['status']=='REVIEW_BLOCKED' else 0
if __name__=='__main__': raise SystemExit(main())

"""Fail-closed, rights-scoped text distribution; not legal or release certification."""
import argparse, hashlib, json, re, stat, zipfile
from pathlib import Path, PurePosixPath

DENY = {'.git', '.venv', '__pycache__', 'runs', 'node_modules', '.env'}
TEXT = {'.py', '.md', '.txt', '.json', '.csv', '.yaml', '.yml', '.js', '.html', '.toml', '.xml', '.mdc', '.sh', '.ps1', '.ini', '.css'}
SECRET = re.compile(rb'(?:sk-(?:proj-)?[A-Za-z0-9_-]{24,}|gh[pousr]_[A-Za-z0-9]{30,}|github_pat_[A-Za-z0-9_]{30,}|AKIA[A-Z0-9]{16}|-----BEGIN (?:RSA |EC |OPENSSH )?PRIVATE KEY-----)')
MAIL = re.compile(rb'\b[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}\b')
MAX = 10_000_000

def digest(data): return hashlib.sha256(data).hexdigest()
def safe_path(name):
    if not isinstance(name, str) or not name or '\\' in name or ':' in name or '\0' in name:
        raise ValueError('unsafe path')
    p = PurePosixPath(name)
    if p.is_absolute() or p.as_posix()!=name or any(x.casefold() in DENY or x.casefold().startswith('audit-') or x in ('.','..') for x in p.parts) or not p.parts:
        raise ValueError('excluded or noncanonical path')
    return p

def read_source(root, name):
    p=safe_path(name); path=root
    for component in p.parts:
        path=path/component
        if path.is_symlink(): raise ValueError('symlink excluded')
    if (path.suffix.lower() not in TEXT and path.name != 'LICENSE') or not path.is_file() or path.stat().st_size>MAX:
        raise ValueError('unsupported or oversize file')
    data=path.read_bytes(); data.decode('utf-8')
    if b'\0' in data or SECRET.search(data): raise ValueError('credential or binary candidate')
    return data

def inventory(root):
    root=Path(root).resolve(); entries=[]
    for p in sorted(root.rglob('*')):
        if not p.is_file() or p.is_symlink(): continue
        name=p.relative_to(root).as_posix()
        try: safe_path(name)
        except ValueError: continue
        try:
            data=read_source(root,name); reason='rights review required'
            if MAIL.search(data): reason+='; email/attribution review required'
            if b'/mnt/data/' in data or re.search(rb'[A-Za-z]:\\Users\\',data): reason+='; local path review required'
            entries.append({'path':name,'sha256':digest(data),'decision':'PENDING','license':'','review_ref':'','reason':reason})
        except (ValueError,OSError,UnicodeError):
            entries.append({'path':name,'sha256':None,'decision':'EXCLUDED','license':'','review_ref':'','reason':'unsupported, oversize, binary or credential candidate'})
    return {'schema':'apex-rights-review-v1','selected_license':'MIT','entries':entries}

def build(root, manifest, out):
    root=Path(root).resolve();out=Path(out).resolve()
    if out.is_relative_to(root): raise ValueError('output must be outside source tree')
    if manifest.get('schema')!='apex-rights-review-v1' or manifest.get('selected_license')!='MIT': raise ValueError('invalid review manifest')
    entries=manifest.get('entries')
    if not isinstance(entries,list): raise ValueError('missing entries')
    seen=set();payload={};records=[]
    for e in entries:
        name=e['path'];safe_path(name);key=name.casefold()
        if key in seen or key=='distribution-rights.json': raise ValueError('duplicate or reserved path')
        seen.add(key);decision=e.get('decision')
        if decision in ('PENDING','EXCLUDED'): continue
        if decision!='APPROVED_MIT' or e.get('license')!='MIT' or not isinstance(e.get('review_ref'),str) or not e['review_ref'].strip():
            raise ValueError('invalid or unsupported approval')
        data=read_source(root,name)
        if digest(data)!=e.get('sha256'): raise ValueError('source changed after review')
        if MAIL.search(data) and e.get('privacy_review')!='APPROVED': raise ValueError('email candidate requires explicit review')
        if (b'/mnt/data/' in data or re.search(rb'[A-Za-z]:\\Users\\',data)) and e.get('privacy_review')!='APPROVED': raise ValueError('local path requires explicit review')
        payload[name]=data;records.append({'path':name,'sha256':digest(data),'license':'MIT'})
    if not payload: raise ValueError('no approved files; no archive produced')
    if 'LICENSE' not in payload and 'LICENSE.txt' not in payload and 'LICENSE.md' not in payload: raise ValueError('approved license grant missing')
    report={'schema':'apex-rights-scoped-bundle-v1','files':sorted(records,key=lambda e:e['path']),'status':'RIGHTS_SCOPED_BUNDLE_REVIEW_ONLY','formal_public_release_eligible':False,'limits':'Manifest decisions are supplied by reviewer; this tool verifies hashes and exclusions, not legal authority, dependency closure or Git history.'}
    payload['distribution-rights.json']=(json.dumps(report,indent=2)+'\n').encode()
    out.parent.mkdir(parents=True,exist_ok=True)
    with zipfile.ZipFile(out,'x',compression=zipfile.ZIP_DEFLATED,compresslevel=9) as z:
        for name,data in sorted(payload.items()):
            info=zipfile.ZipInfo(name,date_time=(1980,1,1,0,0,0));info.compress_type=zipfile.ZIP_DEFLATED;info.external_attr=(stat.S_IFREG|0o644)<<16;z.writestr(info,data)
    return report

def main():
    p=argparse.ArgumentParser();p.add_argument('mode',choices=['inventory','build']);p.add_argument('--root',type=Path,default=Path('.'));p.add_argument('--out',type=Path,required=True);p.add_argument('--manifest',type=Path);a=p.parse_args()
    if a.mode=='inventory':
        r=inventory(a.root);a.out.parent.mkdir(parents=True,exist_ok=True);a.out.write_text(json.dumps(r,indent=2)+'\n',encoding='utf-8');print(f"Review entries: {len(r['entries'])}");return 0
    if not a.manifest:p.error('--manifest required')
    try:r=build(a.root,json.loads(a.manifest.read_text(encoding='utf-8')),a.out)
    except (ValueError,OSError,KeyError,TypeError) as e:print('BLOCKED:',str(e));return 2
    print(r['status']);return 0
if __name__=='__main__':raise SystemExit(main())

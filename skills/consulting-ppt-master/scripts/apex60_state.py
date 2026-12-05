"""Authenticated resume checkpoints. A caller-held 256-bit key is required to resume.
This prevents unkeyed on-disk journal edits; it is not a remote identity or proof of expert review.
Never write, report or bundle the key. A key-holder or modified program can still forge records.
"""
import hashlib,hmac,json,os,re,tempfile
from pathlib import Path
from apex56_integrity import load,save,sha
STAGES=('PREPARED','CANDIDATES','SELECTED','SCREENED','RELEASE_REVIEW_REQUIRED')
FILES=(('prepare.json','prepare.v55.json'),('build.json','build.v55.json'),('select.json','select.v55.json'),('screen.json','actual.pdf','premium-audit.json','visual-review-workorder.json'),('release-review.json',))
TREES=((),('candidates',),('selected',),('screens',),('gates',))

def key():
    s=os.environ.get('APEX_CHECKPOINT_KEY','')
    if not s:return None
    if not re.fullmatch(r'[0-9a-fA-F]{64}',s):raise ValueError('APEX_CHECKPOINT_KEY must be 32 random bytes encoded as 64 hex characters')
    return bytes.fromhex(s)

def code_manifest(root):
    root=Path(root).resolve();out={}
    for p in sorted(root.rglob('*')):
        if '__pycache__' in p.parts or p.suffix in ('.pyc','.pyo'):continue
        if p.is_symlink():raise ValueError('symbolic link in execution tree')
        if p.is_file():out[str(p.relative_to(root))]=sha(p)
    return out

def tag(state,root,k):
    body={n:v for n,v in state.items() if n!='auth'}
    data=json.dumps({'root':str(Path(root).resolve()),'state':body},ensure_ascii=False,sort_keys=True,separators=(',',':'),allow_nan=False).encode()
    return hmac.new(k,data,hashlib.sha256).hexdigest()

def save_state(path,state,k):
    state.pop('auth',None)
    if k:state['auth']=tag(state,Path(path).parent,k)
    path=Path(path);path.parent.mkdir(parents=True,exist_ok=True)
    if path.is_symlink():raise ValueError('checkpoint journal must not be a symlink')
    # Commit a complete journal atomically. An interrupted write must not truncate the last authenticated state.
    fd,name=tempfile.mkstemp(prefix='.checkpoint-',dir=path.parent);tmp=Path(name)
    try:
        with os.fdopen(fd,'w',encoding='utf-8') as f:
            json.dump(state,f,ensure_ascii=False,indent=2,allow_nan=False);f.flush();os.fsync(f.fileno())
        os.replace(tmp,path)
    finally:tmp.unlink(missing_ok=True)

def verify_state(path,state,k,toolchain):
    if not k:raise ValueError('resume blocked: externally held checkpoint key required; start a new run')
    if not isinstance(state.get('auth'),str) or not hmac.compare_digest(state['auth'],tag(state,Path(path).parent,k)):raise ValueError('checkpoint authentication failed')
    if state.get('toolchain')!=toolchain:raise ValueError('execution code or support assets changed: start a new run')
    stage=state.get('stage');expected=[] if stage=='NEW' else list(STAGES[:STAGES.index(stage)+1]) if stage in STAGES else None
    if expected is None or [x.get('stage') for x in state.get('history',[])]!=expected:raise ValueError('checkpoint transition history invalid')
    f={x for s in FILES[:len(expected)] for x in s};t={x for s in TREES[:len(expected)] for x in s}
    if set(state.get('files',{}))!=f or set(state.get('trees',{}))!=t:raise ValueError('checkpoint mandatory evidence inventory incomplete or unexpected')
    if 'SELECTED' in expected and not re.fullmatch(r'[0-9a-f]{64}',state.get('selection_sha256','')):raise ValueError('selection binding missing')
    return True

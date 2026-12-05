"""Conservative source-version comparison. Matching locators are not semantic equivalence.
Original files are read-only, no external calls, no automatic trace approval or remapping.
"""
import argparse,collections,json
from pathlib import Path
from apex56_integrity import inventory,sha,save,stable,numeric_tokens,load
from apex63_release import input_file

def need(ok,msg):
    if not ok:raise ValueError(msg)

def index(inv):
    need(not inv['blockers'],'parser blockers prevent version comparison')
    result={}
    for u in inv['units']:
        k=(u['locator'],u['kind']);need(k not in result,'ambiguous locator: '+str(k));result[k]=u
    return result

def unit_hash(u):
    return stable(json.dumps({k:u.get(k) for k in ('kind','text','review_required','details')},ensure_ascii=False,sort_keys=True,separators=(',',':')))

def compare(root,old,new):
    root=Path(root).resolve();p=input_file(root,old);q=input_file(root,new);need(p!=q,'distinct source versions required')
    before,after=sha(p),sha(q);a=index(inventory(root,[old]));b=index(inventory(root,[new]));rows=[];counts=collections.Counter()
    for key in sorted(a.keys()|b.keys()):
        x,y=a.get(key),b.get(key);hx=unit_hash(x) if x else None;hy=unit_hash(y) if y else None
        review=bool((x and x.get('review_required')) or (y and y.get('review_required')))
        state='ADDED' if not x else 'REMOVED' if not y else 'CHANGED' if hx!=hy else 'REVIEW_REQUIRED' if review and before!=after else 'SAME_EXTRACTED_UNIT'
        nums_a=numeric_tokens(x['text']) if x else collections.Counter();nums_b=numeric_tokens(y['text']) if y else collections.Counter()
        rows.append({'locator':key[0],'kind':key[1],'state':state,'old_id':x['id'] if x else None,'new_id':y['id'] if y else None,'old_unit_sha256':hx,'new_unit_sha256':hy,'numeric_change':nums_a!=nums_b,'requires_trace_review':state!='SAME_EXTRACTED_UNIT' or before!=after or (x and y and x['id']!=y['id']),'requires_visual_review':review});counts[state]+=1
    need(sha(p)==before and sha(q)==after,'source changed during comparison')
    return {'schema':'apex-source-diff-v1','status':'REVIEW_REQUIRED' if before!=after else 'IDENTICAL_FILE_BYTES','old_sha256':before,'new_sha256':after,'counts':dict(counts),'rows':rows,'automatic_remap':False,'limits':'Exact locator and extracted-content comparison. Insertions may shift locators; no inferred semantic match. Any changed file requires trace revalidation, including opaque resources.'}

if __name__=='__main__':
    a=argparse.ArgumentParser(description=__doc__);a.add_argument('--root',required=True);a.add_argument('--old',required=True);a.add_argument('--new',required=True);a.add_argument('--out',required=True);x=a.parse_args();out=Path(x.out);need(not out.exists(),'output must be new');r=compare(x.root,x.old,x.new);save(out,r);print(r['status'],r['counts'])

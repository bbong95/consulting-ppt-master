"""Actual-render-bound specialist review work orders. No invented reviewer or PASS."""
import hashlib,json

def fingerprint(obj):return hashlib.sha256(json.dumps(obj,sort_keys=True,ensure_ascii=False,separators=(',',':')).encode()).hexdigest()
def workorder(screen):
 v=screen['visual'];return {'schema':'apex57-visual-review-v1','artifact_hashes':screen['artifacts'],'pages':[{'slide':p['slide'],'render_sha256':p['sha256'],'render_path':p['image'],'decision':'PENDING','critique':''} for p in v['pages']], 'warnings':[{'index':i,'fingerprint':fingerprint(w),'risk':w,'decision':'PENDING','rationale':''} for i,w in enumerate(v['warnings'])],'reviewer':'','semantic_review':'','office_editability_review':'','visual_review':'','decision':'PENDING','visual_warning_count':len(v['warnings']),'instructions':'Inspect every actual render at presentation resolution. Confirm each warning is intentional or false positive with evidence, or fix and produce new render. Never approve on manifest alone.'}
def verify(screen,review):
 w=workorder(screen);errors=[]
 if review.get('schema')!=w['schema'] or review.get('artifact_hashes')!=w['artifact_hashes']:errors.append('review not bound to final artifacts')
 for k in ('reviewer','semantic_review','office_editability_review','visual_review'):
  if not isinstance(review.get(k),str) or not review[k].strip():errors.append('missing '+k)
 if review.get('decision')!='ACCEPT':errors.append('specialist did not accept')
 expected={p['slide']:p for p in w['pages']};actual=review.get('pages',[]);by={p.get('slide'):p for p in actual}
 if len(by)!=len(actual) or set(by)!=set(expected):errors.append('incomplete/duplicate page review')
 for i,p in expected.items():
  a=by.get(i,{})
  if a.get('render_sha256')!=p['render_sha256'] or a.get('decision')!='ACCEPT' or not isinstance(a.get('critique'),str) or not a['critique'].strip():errors.append('page review incomplete/stale: '+str(i))
 expected={p['index']:p for p in w['warnings']};actual=review.get('warnings',[]);by={p.get('index'):p for p in actual}
 if len(by)!=len(actual) or set(by)!=set(expected) or review.get('visual_warning_count')!=len(expected):errors.append('incomplete/duplicate warning review')
 for i,p in expected.items():
  a=by.get(i,{})
  if a.get('fingerprint')!=p['fingerprint'] or a.get('decision') not in ('FALSE_POSITIVE','INTENTIONAL') or not isinstance(a.get('rationale'),str) or not a['rationale'].strip():errors.append('warning unresolved/stale: '+str(i))
 if screen['visual']['critical'] or screen['errors']:errors.append('critical/structural errors cannot be waived')
 return {'status':'BLOCKED' if errors else 'REVIEW_RECORD_BOUND_ONLY','errors':errors,'limitation':'Review content and reviewer identity require genuine independent specialist; hashes do not establish independent review.'}

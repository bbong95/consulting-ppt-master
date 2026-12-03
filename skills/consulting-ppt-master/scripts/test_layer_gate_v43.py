"""Run regression against a real rendered project fixture supplied by caller."""
import argparse,json,tempfile
from pathlib import Path
from layer_gate_v43 import audit
p=argparse.ArgumentParser();p.add_argument('manifest');p.add_argument('--pptx',required=True);p.add_argument('--html',required=True);p.add_argument('--browser',required=True);a=p.parse_args()
r=audit(a.manifest,a.pptx,a.html,a.browser);assert r['verdict']=='STRUCTURE_PASS',r;print('PASS actual layered project')
r=audit(a.manifest,a.pptx,a.html);assert r['verdict']=='BLOCKED' and 'browser evidence absent' in r['errors'];print('PASS missing browser evidence blocked')
path=Path(a.manifest).resolve();m=json.loads(path.read_text());e=next(e for s in m['slides'] for e in s['elements'] if e.get('text'));e['text']+=' [mutation]';tmp=path.parent/'_layer_gate_mutation_test.json'
try:
 tmp.write_text(json.dumps(m,ensure_ascii=False));r=audit(tmp,a.pptx,a.html,a.browser);assert r['verdict']=='BLOCKED' and any('text mismatch' in x for x in r['errors']);print('PASS altered text blocked')
finally:tmp.unlink(missing_ok=True)

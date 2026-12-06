"""Release backlog completeness and evidence binding. A valid register is not approval.
Never promotes a self-declared PASS or a regression report into real-world certification.
"""
from pathlib import Path
import argparse,collections,re
from apex56_integrity import load,save,sha
from apex63_release import input_file
REQUIRED={*(f'P0-{i:02}' for i in range(1,11)),*(f'P1-{i:02}' for i in range(1,11)),*(f'E{i:02}' for i in range(1,14)),*(f'UPG-{i:03}' for i in range(1,101))}
STATES={'VERIFIED_SCOPE','PARTIAL','BLOCKED_EXTERNAL','OPEN','RESOLVED_SCREEN'}
HISTORICAL_RC5={'VIS-04-14','VIS-04-28','VIS-04-44','VIS-08-47','VIS-13-44','VIS-14-28','VIS-14-44','VIS-15-30','VIS-23-30','VIS-28-44','VIS-45-46','VIS-45-48','VIS-46-48','VIS-47-54',*(f'FIX-{i:03}' for i in range(1,6))}
REQUIRED_CURRENT=REQUIRED|HISTORICAL_RC5|{f'RC6-{i:03}' for i in range(1,9)}

REQUIRED_RC7=REQUIRED_CURRENT|{f'RC7-{i:03}' for i in range(1,4)}
REQUIRED_RC8=REQUIRED_RC7|{'VIS-13-14'}|{f'RC8-{i:03}' for i in range(1,5)}
REQUIRED_RC9=REQUIRED_RC8|{f'RC9-{i:03}' for i in range(1,4)}
REQUIRED_RC10=REQUIRED_RC9|{f'RC10-{i:03}' for i in range(1,4)}
REQUIRED_RC11=REQUIRED_RC10|{f'RC11-{i:03}' for i in range(1,5)}
REQUIRED_RC12=REQUIRED_RC11|{f'RC12-{i:03}' for i in range(1,5)}
REQUIRED_V61=REQUIRED_RC12|{f'V61-{i:03}' for i in range(1,26)}
REQUIRED_V70=REQUIRED_V61|{f'V70-{i:03}' for i in range(1,31)}
REQUIRED_V71=REQUIRED_V70|{f'A{i:02}' for i in range(1,37)}|{f'DS{i:02}' for i in range(1,13)}
REQUIRED_NIA={f'NI{i:02}' for i in range(1,49)}
REQUIRED_V71_NIA=REQUIRED_V71|REQUIRED_NIA
CURRENT_VERSION='7.0.0'
CURRENT_SCHEMA='apex-v7-acceptance-register-v1'
V71_VERSION='7.1.0-ec'
V71_SCHEMA='apex-v71-acceptance-register-v1'
V71_NIA_VERSION='7.1.0-nia-ec'
V71_NIA_SCHEMA='apex-v71-nia-acceptance-register-v1'

def validate(register,root,expected_version=None):
    errors=[];rows=register.get('items',[]);ids=[r.get('id') for r in rows];counts=collections.Counter(ids)
    schema=register.get('schema');version=register.get('version')
    schema_map={'apex-v6-acceptance-register-v1':REQUIRED,'apex-v6-acceptance-register-v2':REQUIRED_CURRENT,'apex-v6-acceptance-register-v3':REQUIRED_RC7,'apex-v6-acceptance-register-v4':REQUIRED_RC8,'apex-v6-acceptance-register-v5':REQUIRED_RC9,'apex-v6-acceptance-register-v6':REQUIRED_RC10,'apex-v6-acceptance-register-v7':REQUIRED_RC11,'apex-v6-acceptance-register-v8':REQUIRED_RC12,'apex-v6-acceptance-register-v9':REQUIRED_RC12,'apex-v6-acceptance-register-v10':REQUIRED_V61,CURRENT_SCHEMA:REQUIRED_V70,V71_SCHEMA:REQUIRED_V71,V71_NIA_SCHEMA:REQUIRED_V71_NIA}
    versions={'6.0.0-rc.5':'apex-v6-acceptance-register-v1','6.0.0-rc.6':'apex-v6-acceptance-register-v2','6.0.0-rc.7':'apex-v6-acceptance-register-v3','6.0.0-rc.8':'apex-v6-acceptance-register-v4','6.0.0-rc.9':'apex-v6-acceptance-register-v5','6.0.0-rc.10':'apex-v6-acceptance-register-v6','6.0.0-rc.11':'apex-v6-acceptance-register-v7','6.0.0-rc.12':'apex-v6-acceptance-register-v8','6.0.0-rc.13':'apex-v6-acceptance-register-v8','6.0.0-rc.14':'apex-v6-acceptance-register-v8','6.0.0-rc.15':'apex-v6-acceptance-register-v8','6.0.0':'apex-v6-acceptance-register-v9','6.1.0':'apex-v6-acceptance-register-v10',CURRENT_VERSION:CURRENT_SCHEMA,V71_VERSION:V71_SCHEMA,V71_NIA_VERSION:V71_NIA_SCHEMA}
    if schema not in schema_map:errors.append('invalid register schema')
    if version is not None and versions.get(version)!=schema:errors.append('version/schema mismatch or unknown version')
    if schema!= 'apex-v6-acceptance-register-v1' and version is None:errors.append('version required')
    if expected_version is not None and version!=expected_version:errors.append('register not bound to requested release version')
    required=schema_map.get(schema,REQUIRED_V70)
    if required-set(ids):errors.append('missing required IDs: '+str(sorted(required-set(ids))))
    if any(v!=1 for v in counts.values()):errors.append('duplicate requirement IDs')
    for r in rows:
        k=r.get('id','?');state=r.get('state')
        if state not in STATES:errors.append(k+': invalid state')
        for key in ('requirement','scope','acceptance','remaining','observed'):
            if not isinstance(r.get(key),str) or not r[key].strip():errors.append(k+': missing '+key)
        if state in ('VERIFIED_SCOPE','RESOLVED_SCREEN') and not r.get('evidence'):errors.append(k+': missing evidence')
        for e in r.get('evidence',[]):
            try:
                f=input_file(root,e['path'])
                if not re.fullmatch(r'[0-9a-f]{64}',e.get('sha256','')) or sha(f)!=e['sha256']:raise ValueError('digest mismatch')
            except Exception as ex:errors.append(k+': evidence invalid: '+str(ex))
    tally=dict(collections.Counter(r.get('state') for r in rows))
    unresolved_ids=[r['id'] for r in rows if r.get('state') in ('PARTIAL','OPEN','BLOCKED_EXTERNAL')]
    return {'status':'REGISTER_BOUND_ONLY' if not errors else 'BLOCKED_INVALID_REGISTER','counts':tally,'item_count':len(rows),'required_baseline_count':len(required),'errors':errors,'unresolved_ids':unresolved_ids,'formal_release_eligible':(not errors and not unresolved_ids),'limits':'Register structure and byte hashes only. VERIFIED_SCOPE is not a certification outside its tested scope. Independent review and live/environment acceptance remain mandatory.'}

if __name__=='__main__':
    a=argparse.ArgumentParser(description=__doc__);a.add_argument('register');a.add_argument('--out',required=True);a.add_argument('--version',default=None,help='Expected release version (defaults to CURRENT_VERSION unless --historical)');a.add_argument('--historical',action='store_true',help='inspect archived register without certifying current package');x=a.parse_args();p=Path(x.register).resolve();expected=None if x.historical else (x.version or CURRENT_VERSION);r=validate(load(p),p.parent,expected);save(x.out,r);print(r['status'],r['counts']);raise SystemExit(2 if r['errors'] or r['unresolved_ids'] else 0)

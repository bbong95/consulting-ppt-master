"""Source-bound chart exploration payload, no invented periods, dates or values.
The static editable chart remains the authoritative representation.
"""
from apex56_charts import validate
from copy import deepcopy
import math

def payload(elements):
    out=[]
    for e in elements:
        if e.get('type')!='chart':continue
        c=e['chart'];validate(c);t=c['type']
        if t in ('bar','column','stacked_bar','stacked_column'):
            # Only use the supported nonnegative, small-multiple comparison scope.
            if len(c['categories'])>20 or len(c['series'])>12 or any(v<0 for s in c['series'] for v in s['values']):continue
            if len({s['name'] for s in c['series']})!=len(c['series']):continue
            out.append({'id':e['id'],'kind':'bar','type':t,'unit':c['unit'],'source_ids':deepcopy(c['source_ids']),'categories':deepcopy(c['categories']),'series':deepcopy(c['series'])})
        elif t=='gantt' and len(c['tasks'])<=60:
            lo=min(r['start'] for r in c['tasks']);hi=max(r['end'] for r in c['tasks'])
            if not math.isfinite(hi-lo) or hi<=lo:continue
            out.append({'id':e['id'],'kind':'timeline','type':t,'unit':c['unit'],'source_ids':deepcopy(c['source_ids']),'tasks':[{'label':r['label'],'start':r['start'],'end':r['end']} for r in c['tasks']]})
    return out

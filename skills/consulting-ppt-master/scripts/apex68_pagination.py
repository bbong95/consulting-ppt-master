"""Bounded lossless pagination for reviewed, unlocked literal/editorial plans.
Never splits a body entry or changes any approved text. Repeated headings are
explicitly mapped to the original source. It is not a premium/locked path.
"""
from copy import deepcopy
from collections import defaultdict
from apex56_integrity import norm, trace_check


def paginate(inv,plan,fits,cap=6):
    if type(cap) is not int or not 1<=cap<=6:raise ValueError('page row cap must be 1..6')
    before=plan['slides'];by={u['id']:u for u in inv['units']};tr=plan['trace'];base=trace_check(inv,tr,len(before))
    if base['errors']:raise ValueError('invalid original trace: '+str(base['errors']))
    if len({x['id'] for x in before})!=len(before):raise ValueError('duplicate source slide IDs')
    old_ids={s['id'] for s in before};reserved=set(old_ids);pages=[];mapping=[];used=defaultdict(list);direct={t['source_id'] for t in tr if t['status']=='direct'}
    for i,s in enumerate(before,1):
        body=s['body'];n=len(body)
        if not 1<=n<=6:raise ValueError('unsupported body count')
        if s['title_source_id'] not in by or any(x['source_id'] not in by for x in body):raise ValueError('unknown source ID')
        def safe(g):
            v=deepcopy(s);v['body']=deepcopy(g)
            fields=[(v['title_source_id'],v['title'])]+[(x['source_id'],x['text']) for x in g]
            for key in {k for k,_ in fields}&direct:
                if not any(k==key and norm(t)==norm(by[k]['text']) for k,t in fields):return False
            return fits(v)
        # Dynamic programming finds minimum page count for contiguous, unchanged
        # entries, with deterministic preference for filling earlier pages.
        dp={n:[]}
        for j in range(n-1,-1,-1):
            alternatives=[]
            for end in range(j+1,min(n,j+cap)+1):
                if end in dp and safe(body[j:end]):alternatives.append([end]+dp[end])
            if alternatives:dp[j]=min(alternatives,key=lambda x:(len(x),tuple(-v for v in x)))
        if 0 not in dp:raise ValueError(f'{s["id"]}: no lossless pagination fits all three layouts; reviewed redesign required')
        start=0
        for k,end in enumerate(dp[0],1):
            v=deepcopy(s);v['body']=deepcopy(body[start:end]);v['id']=s['id'] if k==1 else f'{s["id"]}__part{k:02}'
            if k>1:
                if v['id'] in reserved:raise ValueError('continuation slide ID collision')
                reserved.add(v['id'])
            pages.append(v);idx=len(pages)
            for source in {v['title_source_id'],*[x['source_id'] for x in v['body']]}:used[source].append(idx)
            mapping.append({'original_slide':i,'original_id':s['id'],'page':idx,'page_id':v['id'],'body_range_1based':[start+1,end],'title_repeated':k>1})
            start=end
    # Index mappings once; preserve full trace without quadratic page scans.
    by_original=defaultdict(list)
    for m in mapping:by_original[m['original_slide']].append(m['page']-1)
    result=deepcopy(plan);result['slides']=pages
    for t in result['trace']:
        old=t['slides'];key=t['source_id'];original={mapping[i-1]['original_slide'] for i in used[key]}
        if t['status'] in ('direct','partial','appendix'):
            if original!=set(old):raise ValueError('pagination would alter original source mapping: '+key)
            t['slides']=used[key]
        elif old or used[key]:raise ValueError('excluded or reference-only source appeared in paginated deck')
    check=trace_check(inv,result['trace'],len(pages))
    if check['errors']:raise ValueError('paginated trace invalid: '+str(check['errors']))
    # Verify losslessness independently of the DP. Compare exact ordered bodies,
    # titles and original slide metadata, with no normalization of authored text.
    for i,s in enumerate(before,1):
        parts=[pages[j] for j in by_original[i]]
        if [b for p in parts for b in p['body']]!=s['body']:raise ValueError('pagination lost or reordered approved entries')
        for p in parts:
            if {k:v for k,v in p.items() if k not in ('id','body')}!={k:v for k,v in s.items() if k not in ('id','body')}:raise ValueError('pagination changed approved title/metadata')
    return result,{'status':'LOSSLESS_PAGINATION_PLAN_ONLY','original_pages':len(before),'pages':len(pages),'row_cap':cap,'mapping':mapping,'release_eligible':False}

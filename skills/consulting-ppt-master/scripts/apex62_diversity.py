"""Bounded deterministic search of actual rendered candidates, with no risk threshold relaxation.
A selected deck is always re-rendered and re-screened. A warning is never waived by selection.
"""
from collections import Counter
import math

THRESHOLD = 8  # identical to apex56_visual_qa

def distance(a,b):
    if not isinstance(a,str) or not isinstance(b,str) or len(a)!=256 or len(b)!=256 or set(a+b)-{'0','1'}:
        raise ValueError('invalid actual 256-bit rendered fingerprint')
    return (int(a,2)^int(b,2)).bit_count()

def select_mixed(candidates, beam_width=48):
    """candidates: named actual rendered screens, same slide order and count.
    Cost is lexicographic: local visual warnings, similar pairs, consecutive layout reuse.
    Keep all prior constraints, never alter content, never fabricate a review.
    """
    if type(beam_width) is not int or not 1<=beam_width<=128:
        raise ValueError('beam width must be 1..128')
    if not isinstance(candidates,dict) or not 3<=len(candidates)<=8:
        raise ValueError('three or more independently rendered candidates required')
    names=sorted(candidates); count=None; pages={}; costs={}
    for name in names:
        s=candidates[name]
        if s.get('errors') or s.get('visual',{}).get('critical'):
            raise ValueError('candidate failed mandatory checks: '+name)
        p=s['visual']['pages']
        if count is None: count=len(p)
        if count<1 or len(p)!=count or [x['slide'] for x in p]!=list(range(1,count+1)):
            raise ValueError('candidate page mapping mismatch')
        pages[name]=p;costs[name]=Counter()
        for x in p:distance(x['fingerprint'],x['fingerprint'])
        for w in s['visual']['warnings']:
            if w['type']=='similar_layout_or_content':continue
            i=w.get('slide')
            if type(i) is not int or not 1<=i<=count:raise ValueError('unmapped local warning')
            costs[name][i-1]+=1
    for i in range(count):
        if len({pages[n][i]['sha256'] for n in names})<3:raise ValueError('insufficient distinct rendered candidates')
    # Keep exactly the original beam ranking and Hamming threshold. Convert each
    # fingerprint once and use multiplicities, so repeating layouts do not cause
    # repeated 256-character validation/conversion for every previous page.
    fingerprints={n:[int(x['fingerprint'],2) for x in pages[n]] for n in names}
    beam=[((0,0,0),(),Counter())];seen=set()
    for i in range(count):
        current={n:fingerprints[n][i] for n in names}
        neighbors={f:{x for x in seen if (x^f).bit_count()<=THRESHOLD} for f in set(current.values())}
        nxt=[]
        for cost,chosen,counts in beam:
            for n in names:
                fp=current[n];local=costs[n][i]
                near=neighbors[fp]
                similar=sum(counts[x] for x in near) if len(near)<=len(counts) else sum(v for x,v in counts.items() if x in near)
                repeat=int(bool(chosen) and chosen[-1]==n)
                nxt.append(((cost[0]+local,cost[1]+similar,cost[2]+repeat),chosen+(n,),counts,fp))
        beam=[]
        for cost,chosen,counts,fp in sorted(nxt,key=lambda x:(x[0],x[1]))[:beam_width]:
            updated=counts.copy();updated[fp]+=1;beam.append((cost,chosen,updated))
        seen.update(current.values())
    best=beam[0][:2]
    # Include each homogeneous baseline; bounded beam is heuristic, not guaranteed optimal.
    for name in names:
        counts=Counter(fingerprints[name]);keys=list(counts)
        similar=sum(v*(v-1)//2 for v in counts.values())+sum(counts[a]*counts[b] for j,a in enumerate(keys) for b in keys[j+1:] if (a^b).bit_count()<=THRESHOLD)
        alt=((sum(costs[name].values()),similar,max(0,count-1)),(name,)*count)
        if alt<best:best=alt
    return {'layouts':list(best[1]),'predicted_cost':list(best[0]),'fingerprints':[pages[n][i]['fingerprint'] for i,n in enumerate(best[1])],'threshold':THRESHOLD,'beam_width':beam_width,'release_eligible':False}

def actual_cost(screen):
    w=screen['visual']['warnings'];return [sum(x['type']!='similar_layout_or_content' for x in w),sum(x['type']=='similar_layout_or_content' for x in w)]

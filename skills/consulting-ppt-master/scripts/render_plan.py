#!/usr/bin/env python3
"""Data-driven native PPTX builder for *new* decks. Python 3 + python-pptx.
Uses explicit geometry in inches; does not infer project data or edit existing master.
Usage: python render_plan.py plan.json output.pptx
"""
import argparse,json,math
from pathlib import Path
from pptx import Presentation
from pptx.util import Inches,Pt
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.chart import XL_CHART_TYPE
from pptx.enum.text import PP_ALIGN
from pptx.oxml.xmlchemy import OxmlElement
import build_gallery as g
SHAPES={'rect':MSO_SHAPE.RECTANGLE,'roundRect':MSO_SHAPE.ROUNDED_RECTANGLE,'ellipse':MSO_SHAPE.OVAL,'homePlate':MSO_SHAPE.PENTAGON,'chevron':MSO_SHAPE.CHEVRON,'blockArrow':MSO_SHAPE.RIGHT_ARROW,'flowChartDecision':MSO_SHAPE.DIAMOND,'cylinder':MSO_SHAPE.CAN,'foldedCorner':MSO_SHAPE.FOLDED_CORNER,'container':MSO_SHAPE.RECTANGLE,'triangle':MSO_SHAPE.ISOSCELES_TRIANGLE,'cube':MSO_SHAPE.CUBE}
CHARTS={'bar':XL_CHART_TYPE.BAR_CLUSTERED,'column':XL_CHART_TYPE.COLUMN_CLUSTERED,'stacked':XL_CHART_TYPE.COLUMN_STACKED,'line':XL_CHART_TYPE.LINE_MARKERS,'donut':XL_CHART_TYPE.DOUGHNUT}

def preflight(plan):
    if not isinstance(plan,dict) or not isinstance(plan.get('slides'),list) or not plan['slides']: raise ValueError('slides must be nonempty')
    W,H=plan.get('canvas_in',[g.W,g.H]); assert W>0 and H>0
    ids=set(); colors=set(g.C)
    def color(v):
        if v not in colors and not (isinstance(v,str) and len(v.lstrip('#'))==6 and all(c in '0123456789abcdefABCDEF' for c in v.lstrip('#'))): raise ValueError('invalid color '+str(v))
    for i,s in enumerate(plan['slides'],1):
        sid=s['slide_id']; assert sid not in ids and sid; ids.add(sid)
        assert isinstance(s['title'],str) and s['title']; assert isinstance(s['governing_message'],str) and s['governing_message']; assert s.get('source_refs'),f'{sid}: missing sources'
        assert s.get('theme','light') in ('light','dark'); assert s.get('transition','none') in ('none','fade')
        by={}
        for e in s['elements']:
            eid=e['id']; assert eid not in by and eid; by[eid]=e
            assert e['type'] in set(SHAPES)|{'text','table','chart'},f'{sid}/{eid}: unsupported component'
            x,y,w,h=e['geometry_in']; assert all(isinstance(n,(int,float)) and math.isfinite(n) for n in (x,y,w,h)); assert x>=0 and y>=0 and w>0 and h>0 and x+w<=W+0.001 and y+h<=H+0.001,f'{sid}/{eid}: geometry outside slide'
            pt=e.get('font_pt',16); assert type(pt) is int and 1<=pt<=120, f'{sid}/{eid}: font_pt must be integer 1..120'
            assert e.get('source_refs') or e.get('decorative') is True,f'{sid}/{eid}: no source'
            for k in ('fill','fg','stroke'):
                if e.get(k): color(e[k])
            if e['type']=='chart':
                assert e['chart_type'] in CHARTS; cats=e['categories']; ss=e['series']; assert cats and ss; assert all(len(r['values'])==len(cats) and all(isinstance(v,(int,float)) and math.isfinite(v) for v in r['values']) for r in ss)
                if e['chart_type']=='donut': assert len(ss)==1 and all(v>=0 for v in ss[0]['values']) and sum(ss[0]['values'])>0
                elif e['chart_type']!='line': assert all(v>=0 for r in ss for v in r['values']), 'negative bar/column data unsupported by this basic renderer'
            if e['type']=='table': assert e['headers'] and e['rows'] and all(len(row)==len(e['headers']) for row in e['rows'])
        for c in s.get('connections',[]):
            assert c['from'] in by and c['to'] in by and c['from']!=c['to']; assert by[c['from']]['type']=='rect' and by[c['to']]['type']=='rect', 'connector endpoints in this renderer must be rect'
            assert c.get('direction','none') in ['none','forward','both']; assert c.get('style','solid')=='solid','dash/dot not supported in basic renderer'; assert c.get('source_refs'); assert c.get('relation')!='병렬' or c.get('direction','none')=='none', 'parallel must not use arrows'
            assert not c.get('label'),'relationship label: create separate text element with source'
    return W,H

def build(plan,out):
    W,H=preflight(plan); prs=Presentation(); prs.slide_width=Inches(W); prs.slide_height=Inches(H)
    g.FONT=plan.get('font','Noto Sans CJK KR')
    for spec in plan['slides']:
        s=prs.slides.add_slide(prs.slide_layouts[6]); dark=spec.get('theme')=='dark'; fg='white' if dark else 'charcoal'; muted='line' if dark else 'slate'; s.background.fill.solid(); s.background.fill.fore_color.rgb=g.rgb('navy' if dark else 'white')
        # explicit custom header is optional; when enabled body region must start below y=1.96
        if spec.get('standard_header',True):
            assert W>=10 and H>=6,'standard header requires widescreen-size canvas'
            for e in spec['elements']: assert e['geometry_in'][1]>=1.96 and e['geometry_in'][1]+e['geometry_in'][3]<=H-.65, f"{spec['slide_id']}/{e['id']}: outside reserved body area"
            g.txt(s,.52,.23,W-1,.34,spec.get('chapter','CONSULTING  /  ELITE'),11,muted,True); g.box(s,.55,.77,.12,.47,fill='red'); g.txt(s,.78,.65,W-1.25,.72,spec['title'],30,fg,True); g.txt(s,.75,1.4,W-1.3,.48,spec['governing_message'],18,muted); g.line(s,.55,H-.58,W-.55,H-.58,'slate' if dark else 'line',.8); g.txt(s,.55,H-.49,W-1.65,.32,spec.get('source_label','근거: '+', '.join(spec['source_refs'])),10,muted); g.txt(s,W-1.1,H-.49,.55,.32,spec['slide_id'],10,muted,True,PP_ALIGN.RIGHT)
        by={}
        for e in spec['elements']:
            x,y,w,h=e['geometry_in']; t=e['type']; size=e.get('font_pt',16); text=e.get('text',''); color=e.get('fg',fg); align={'left':PP_ALIGN.LEFT,'center':PP_ALIGN.CENTER,'right':PP_ALIGN.RIGHT}[e.get('align','center')]
            if t in SHAPES: a=g.box(s,x,y,w,h,text,e.get('fill','dark_panel' if dark else 'gray'),e.get('stroke'),size,color,e.get('bold',False),SHAPES[t],align); a.name=e['id']; by[e['id']]=a
            elif t=='text': a=g.txt(s,x,y,w,h,text,size,color,e.get('bold',False),align); a.name=e['id']; by[e['id']]=a
            elif t=='table': g.table(s,e['headers'],e['rows'],x,y,w,h,e.get('widths'))
            else: g.chart(s,CHARTS[e['chart_type']],e['categories'],[(r['name'],r['values']) for r in e['series']],x,y,w,h)
        for c in spec.get('connections',[]):
            a,b=by[c['from']],by[c['to']]; vert=c.get('axis','horizontal')=='vertical'; z=g.link(s,a,b,c.get('direction','none')!='none',vert,c.get('fg','slate'))
            if c.get('direction')=='both': q=OxmlElement('a:headEnd'); q.set('type','triangle'); z._element.spPr.ln.append(q)
        s.notes_slide.notes_text_frame.text=spec.get('notes','')+'\n근거 ID: '+', '.join(spec['source_refs'])
        if spec.get('transition')=='fade':
            z=OxmlElement('p:transition'); z.set('spd','med'); z.append(OxmlElement('p:fade')); ext=s._element.find('{http://schemas.openxmlformats.org/presentationml/2006/main}extLst'); timing=s._element.find('{http://schemas.openxmlformats.org/presentationml/2006/main}timing'); before=timing if timing is not None else ext
            if before is not None: before.addprevious(z)
            else: s._element.append(z)
    prs.save(str(out)); print(f'{len(prs.slides)} slides -> {out}')
if __name__=='__main__':
    ap=argparse.ArgumentParser(description=__doc__); ap.add_argument('plan',type=Path); ap.add_argument('output',type=Path); args=ap.parse_args(); build(json.loads(args.plan.read_text(encoding='utf-8')),args.output)

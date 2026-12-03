import unittest,copy,json
import fitz
from pathlib import Path
from editorial_scene_v54 import FAMILIES,THEMES,scene_for,validate_graph
from editorial_scene_v52 import check_elements
from visual_screen_v54 import paint_order_risks

def graph(layout='network'):
    sp=dict(layout=layout,title='명시된 관계를 검증합니다',kicker='SYNTHETIC TEST',conclusion='입력에 명시된 연결 관계만 표현',evidence_ids=['E1'],items=[dict(id=x,title='노드 '+x,evidence_ids=['E1']) for x in 'ABC'],edges=[dict(id='E-1',**{'from':'A','to':'B'},directed=True,label='연결 1',evidence_ids=['E1']),dict(id='E-2',**{'from':'A','to':'C'},directed=True,label='연결 2',evidence_ids=['E1'])])
    if layout=='cycle':sp['edges'][1]['from']='B';sp['edges'].append(dict(id='E-3',**{'from':'C','to':'A'},directed=True,label='환류',evidence_ids=['E1']))
    return sp
class Tests(unittest.TestCase):
 def test_graph_variants(self):
    for kind in ('network','hierarchy','cycle'):
     for theme in THEMES:
      for v in FAMILIES[kind]:
       s=scene_for(graph(kind),theme,v);check_elements(s.elements);self.assertFalse(s.fit_flags,s.fit_flags);self.assertEqual(sum(bool(e.get('edgeMain')) for e in s.elements),len(graph(kind)['edges']))
 def test_comparison_variants(self):
    for n in (2,3,4):
     sp=graph();sp.update(layout='comparison',items=[dict(title=f'대안 {i}',detail='동일 기준에서 비교',evidence_ids=['E1']) for i in range(n)])
     for theme in THEMES:
      for v in FAMILIES['comparison']:
       s=scene_for(sp,theme,v);check_elements(s.elements);self.assertFalse(s.fit_flags,s.fit_flags)
 def test_feature_variants(self):
    for n in (2,3,4):
     sp=graph();sp.update(layout='feature',asset='illustration',asset_caption='개념 이미지',asset_aspect=1.4,items=[dict(title=f'구성 {i}',detail='검토된 시각적 정박점',anchor=[.35+.15*(i%2),.12+i*.23],evidence_ids=['E1']) for i in range(n)])
     for theme in THEMES:
      for v in FAMILIES['feature']:
       s=scene_for(sp,theme,v);check_elements(s.elements);self.assertFalse(s.fit_flags,s.fit_flags)
 def test_unknown_edge(self):
    s=graph();s['edges'][0]['to']='D';self.assertRaises(ValueError,validate_graph,s)
 def test_unknown_evidence(self):
    s=graph();s['items'][0]['evidence_ids']=['NONE'];self.assertRaises(ValueError,validate_graph,s)
 def test_invalid_scenario(self):
    s=graph();s['states']=[dict(name='상태',description='설명',active_edges=['E-3'],evidence_ids=['E1'])];self.assertRaises(ValueError,validate_graph,s)
 def test_invalid_hierarchy(self):
    s=graph('hierarchy');s['edges'][0]['from']='C';s['edges'][1]['from']='B';self.assertRaises(ValueError,validate_graph,s)
 def test_invalid_cycle(self):self.assertRaises(ValueError,validate_graph,graph('cycle')|{'edges':graph()['edges']})
 def test_opaque_cover(self):
    with fitz.open() as d:
     p=d.new_page();p.insert_text((60,100),'OCCLUDED');p.draw_rect(fitz.Rect(40,70,220,110),fill=(1,1,1),color=None);self.assertTrue(paint_order_risks(p))
 def test_correct_paint_order(self):
    with fitz.open() as d:
     p=d.new_page();p.draw_rect(fitz.Rect(40,70,220,110),fill=(1,1,1),color=None);p.insert_text((60,100),'VISIBLE');self.assertFalse(paint_order_risks(p))
 def test_anchor_collision(self):
    sp=graph();sp.update(layout='feature',asset='a',asset_caption='개념 이미지',asset_aspect=1.0,items=[dict(title='요소',detail='설명',anchor=[.5,.5],evidence_ids=['E1'])]*2);self.assertRaises(ValueError,scene_for,sp,'editorial','art-left')
if __name__=='__main__':unittest.main(verbosity=2)

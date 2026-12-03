import unittest, json, tempfile
from pathlib import Path
from semantic_scene_v51 import compile_brief
from universal_render_v51 import render
from pptx import Presentation
class Universal(unittest.TestCase):
 def spec(self,layout,**kw):return dict(title='테스트용 의사결정',kicker='SYNTHETIC TEST',conclusion='검증용 가상 입력',sources=['fixture only'],layout=layout,**kw)
 def test_education(self):
  a=self.spec('pipeline',items=[{'title':'학습','detail':'기초 개념'},{'title':'실습','detail':'실제 활동'},{'title':'평가','detail':'학습 확인'}]);e,q=compile_brief(a);self.assertFalse(q['fit_flags']);self.assertTrue(any('실습' in x.get('text','') for x in e))
 def test_finance(self):
  e,q=compile_brief(self.spec('ledger',groups=[{'title':'수입','lines':['판매','서비스']},{'title':'지출','lines':['인건비','운영비']}],output='차액 검토'));self.assertFalse(q['fit_flags']);self.assertTrue(any('차액' in x.get('text','') for x in e))
 def test_health_operations(self):
  e,q=compile_brief(self.spec('matrix',headers=['업무','담당'],rows=[['접수','원무'],['검토','담당자']]));self.assertFalse(q['fit_flags'])
 def test_invalid_source(self):
  with self.assertRaises(ValueError):compile_brief(dict(layout='pipeline',sources=[]))
 def test_chart_clipping(self):
  with self.assertRaises(ValueError):compile_brief(self.spec('chart',values=[5,10],categories=['A','B'],max=5))
 def test_generic_render(self):
  with tempfile.TemporaryDirectory() as t:
   d=Path(t);brief=d/'brief.json';brief.write_text(json.dumps({'title':'Synthetic cross-domain test','slides':[self.spec('pipeline',items=[{'title':'교육','detail':'연습'},{'title':'평가','detail':'확인'}]),self.spec('ledger',groups=[{'title':'수입','lines':['서비스']},{'title':'지출','lines':['운영']}],output='비교'),self.spec('chart',values=[5,10],categories=['A','B'],series_name='건수',unit='건')]},ensure_ascii=False));r=render(brief,d/'a.pptx',d/'a.html',(Path(__file__).parent.parent/'assets/apex/d3.v3.min.js'));self.assertEqual(len(Presentation(d/'a.pptx').slides),3);self.assertEqual(len(r),3);self.assertIn('d3.select', (d/'a.html').read_text());self.assertFalse(any(x['fit_flags'] for x in r))
if __name__=='__main__':unittest.main(verbosity=2)

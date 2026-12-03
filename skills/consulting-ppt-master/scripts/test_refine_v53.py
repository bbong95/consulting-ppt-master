import unittest
from editorial_scene_v53 import FAMILIES,THEMES,scene_for
from editorial_scene_v52 import check_elements
from refine_v53 import candidate_specs,check_visible
class RefinementTests(unittest.TestCase):
 def fixture(self,layout='formula',n=3):
  return dict(layout=layout,title='검증된 정보 관계를 제시합니다',kicker='DESIGN TEST',conclusion='근거에 맞춰 결과를 설명합니다',output='합산 결과',items=[dict(title=f'항목 {i+1}',detail='실제 관계를 설명하는 문구',period=f'{i+1}단계') for i in range(n)])
 def test_layouts_themes(self):
  for theme in THEMES:
   for kind,variants in FAMILIES.items():
    for count in (2,3,4):
     for v in variants:
      with self.subTest(theme=theme,layout=kind,count=count,variant=v):
       spec=self.fixture(kind,count);s=scene_for(spec,theme,v);check_elements(s.elements);self.assertFalse(s.fit_flags,s.fit_flags)
       content=' '.join(e.get('text','') for e in s.elements)
       for a in spec['items']:self.assertIn(a['title'],content);self.assertIn(a['detail'],content)
 def test_invalid_relation(self):
  with self.assertRaises(ValueError):scene_for(self.fixture(),'editorial','rail')
 def test_unknown_layout(self):
  with self.assertRaises(ValueError):candidate_specs(self.fixture('matrix'))
 def test_excess_items(self):
  with self.assertRaises(ValueError):scene_for(self.fixture(n=5),'editorial','equation')
 def test_missing_output(self):
  s=self.fixture();del s['output']
  with self.assertRaises(ValueError):candidate_specs(s)
 def test_missing_render_text(self):
  class P:
   def get_text(self):return '검증된 텍스트'
  self.assertEqual(check_visible(P(),['검증된 텍스트','누락']),['누락'])
 def test_dense_text(self):
  s=self.fixture();s['items'][0]['detail']='단어 '*600
  self.assertTrue(scene_for(s,'editorial','equation').fit_flags)
if __name__=='__main__':unittest.main(verbosity=2)

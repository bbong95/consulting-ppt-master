"""Regression for source-bound matrix layouts, collision-safe coordinate evidence and register consistency."""
import copy,tempfile,unittest
from pathlib import Path
from apex67_matrix import plan,callouts,clusters
from apex58_patterns import compile_deck
from test_apex58 import pattern_fixture,S
class Matrix(unittest.TestCase):
 def setUp(self): self.p=pattern_fixture('P46');self.t=tempfile.TemporaryDirectory();self.r=Path(self.t.name)
 def tearDown(self):self.t.cleanup()
 def compile(self):return compile_deck({'schema':'apex-pattern-brief-v1','slides':[self.p]},self.r)['slides'][0]
 def test_exact_values(self):
  self.p['points'][0].update(x=2.123456789123,y=0.00000013);r=self.compile();self.assertEqual(r['matrix_evidence']['ledger'][0]['x'],2.123456789123);self.assertTrue(any('2.123456789123' in e.get('text','') for e in r['elements']))
 def test_coincident(self):
  self.p['points'][1].update(x=2,y=3);r=plan(self.p);self.assertEqual(len(r['markers']),1);self.assertEqual(r['markers'][0]['numbers'],[1,2]);self.assertEqual(len(r['ledger']),2)
 def test_close_points(self):
  self.p['points']=[dict(label=str(i),x=5+i*.0001,y=5,source_ids=S) for i in range(12)];r=plan(self.p);display=clusters(r['markers'],[180,228,620,366],r['bounds']);self.assertEqual(len(display),1);self.assertEqual(len(display[0]['coordinates']),12);self.assertEqual(len(display[0]['numbers']),12);self.assertEqual(len(r['ledger']),12);self.assertEqual(len(self.compile()['matrix_evidence']['display_clusters']),1)
 def test_separated_points(self):
  self.p['points']=[dict(label=str(i),x=(i%4)*2.5+1,y=(i//4)*3+1,source_ids=S) for i in range(12)];r=plan(self.p);tags=callouts(r['markers'],[180,228,620,366],r['bounds']);self.assertEqual(len(tags),12)
  for i,t in enumerate(tags):
   for u in tags[:i]:
    a,b=t['box'],u['box'];self.assertTrue(a[0]+a[2]<=b[0] or b[0]+b[2]<=a[0] or a[1]+a[3]<=b[1] or b[1]+b[3]<=a[1])
 def test_exact_boundary(self):
  self.p['points']=[dict(label='경계',x=0,y=10,source_ids=S)];r=plan(self.p);t=callouts(r['markers'],[180,228,620,366],r['bounds'])[0];self.assertEqual(t['anchor'],[180,228]);self.compile()
 def test_region_source(self):
  self.p['thresholds']=[5,5];self.p['regions']=[dict(quadrant=q,label=q,tone='neutral',source_ids=S) for q in ('upper_left','upper_right','lower_left','lower_right')];r=self.compile();self.assertEqual(len(r['matrix_evidence']['regions']),4);self.p['regions'][0]['source_ids']=['unknown'];self.assertRaises(ValueError,self.compile)
 def test_partial_region(self):self.p['thresholds']=[5,5];self.p['regions']=[dict(quadrant='upper_left',label='A',tone='neutral',source_ids=S)];self.assertRaises(ValueError,self.compile)
 def test_unknown_tone(self):self.p['thresholds']=[5,5];self.p['regions']=[dict(quadrant=q,label=q,tone='unknown',source_ids=S) for q in ('upper_left','upper_right','lower_left','lower_right')];self.assertRaises(ValueError,self.compile)
 def test_no_inferred_risk(self):
  self.assertEqual(plan(self.p)['regions'],{});self.assertFalse(plan(self.p)['explicit_thresholds']);r=self.compile();self.assertFalse(any('고위험' in e.get('text','') for e in r['elements']))
 def test_explicit_threshold(self):self.p['thresholds']=[2.5,7.5];r=self.compile();self.assertTrue(r['matrix_evidence']['explicit_thresholds']);self.assertTrue(any(e.get('text')=='2.5' for e in r['elements']))
 def test_span_overflow(self):self.p['bounds']=[-1e308,1e308,0,10];self.assertRaises(ValueError,plan,self.p)
 def test_point_unknown_source(self):self.p['points'][0]['source_ids']=['unknown'];self.assertRaises(ValueError,plan,self.p)
 def test_all_patterns_matrix(self):
  for pid in ('P45','P46','P48'):
   self.p=pattern_fixture(pid);r=self.compile();self.assertEqual(len(r['matrix_evidence']['ledger']),2);self.assertEqual(len(r['matrix_evidence']['markers']),2)
 def test_regions_require_thresholds(self):
  self.p['regions']=[dict(quadrant=q,label=q,tone='neutral',source_ids=S) for q in ('upper_left','upper_right','lower_left','lower_right')];self.assertRaises(ValueError,self.compile)
 def test_graph_labels(self):
  self.p=pattern_fixture('P14');self.p['edges'][0]['label']='조건 A';self.p['edges'][1]['label']='조건 B';r=self.compile();self.assertTrue(any('조건 A' in e.get('text','') for e in r['elements']));self.assertTrue(any('조건 B' in e.get('text','') for e in r['elements']));self.assertEqual(len([e for e in r['elements'] if e['type']=='connector']),2);self.assertEqual(r['relation_evidence'],self.p['edges'])
 def test_undirected_label(self):
  self.p=pattern_fixture('P13');self.p['edges'][0].update(label='명시 관계',directed=False);r=self.compile();self.assertTrue(any(' - ' in e.get('text','') and '명시 관계' in e['text'] for e in r['elements']));self.assertEqual(sum(e.get('directed') is False for e in r['elements']),1)
 def scorecard(self):
  self.p=pattern_fixture('P47');self.p.pop('headers');self.p.pop('rows');self.p.update(score_scale=[0,100],score_unit='점',scores=[dict(id='S1',label='정확성',value=80,target=90,source_ids=S),dict(id='S2',label='완전성',value=95,target=95,source_ids=S)])
 def test_scorecard_exact(self):
  self.scorecard();r=self.compile();self.assertEqual(r['scorecard_evidence']['rows'][0]['value'],80);self.assertEqual(r['scorecard_evidence']['rows'][0]['target'],90);self.assertTrue(any(e.get('text')=='80 점 / 목표 90' for e in r['elements']));self.assertTrue(any(e.get('box',[0,0,0,0])[2]==460 for e in r['elements']))
 def test_scorecard_invalid(self):self.scorecard();self.p['scores'][0]['target']=101;self.assertRaises(ValueError,self.compile)
 def test_scorecard_zero(self):self.scorecard();self.p['scores'][0]['value']=0;r=self.compile();self.assertTrue(any(e.get('text')=='0 점 / 목표 90' for e in r['elements']))
 def test_no_discard_categorical(self):self.scorecard();self.p['rows']=[{'cells':['기존 평가'],'source_ids':S}];self.assertRaises(ValueError,self.compile)
 def test_group_edge_label(self):
  self.p=pattern_fixture('P30');self.p['edges'][0]['label']='명시된 배치 관계';r=self.compile();self.assertTrue(any('명시된 배치 관계' in e.get('text','') for e in r['elements']));self.assertEqual(r['relation_evidence'],self.p['edges'])
class Register(unittest.TestCase):
 def setUp(self):
  from apex64_acceptance import REQUIRED_RC8
  CURRENT_SCHEMA,CURRENT_VERSION="apex-v6-acceptance-register-v4","6.0.0-rc.8"
  self.t=tempfile.TemporaryDirectory();self.r=Path(self.t.name);self.reg={'schema':CURRENT_SCHEMA,'version':CURRENT_VERSION,'items':[{'id':i,'requirement':'test','scope':'test','acceptance':'test','remaining':'test','observed':'test','state':'PARTIAL','evidence':[]} for i in sorted(REQUIRED_RC8)]}
 def tearDown(self):self.t.cleanup()
 def test_current(self):
  from apex64_acceptance import validate
  CURRENT_VERSION="6.0.0-rc.8"
  self.assertFalse(validate(self.reg,self.r,CURRENT_VERSION)['errors']);self.reg['items'].pop();self.assertTrue(validate(self.reg,self.r,CURRENT_VERSION)['errors'])
 def test_unknown_version(self):
  from apex64_acceptance import validate
  self.reg['version']='6.0.0';self.assertTrue(validate(self.reg,self.r)['errors'])
 def test_downgrade(self):
  from apex64_acceptance import validate,CURRENT_VERSION,REQUIRED_RC7
  self.reg['version']='6.0.0-rc.7';self.reg['schema']='apex-v6-acceptance-register-v3';self.reg['items']=[x for x in self.reg['items'] if x['id'] in REQUIRED_RC7];self.assertFalse(validate(self.reg,self.r)['errors']);self.assertTrue(validate(self.reg,self.r,CURRENT_VERSION)['errors'])
if __name__=='__main__':unittest.main()

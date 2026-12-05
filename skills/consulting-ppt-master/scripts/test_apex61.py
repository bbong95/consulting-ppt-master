import tempfile, unittest, copy
from pathlib import Path
from apex61_legacy_chart import chart_contract
from apex61_workflow import source_map,plan_literal,plan_explicit,verify_sources,classify
from apex56_integrity import sha
from semantic_gate_v51 import audit
class UpgradeTests(unittest.TestCase):
 def setUp(self):
  self.t=tempfile.TemporaryDirectory();self.r=Path(self.t.name);self.f=self.r/'source.txt';self.f.write_text('사업관리 일정관리 기준입니다.\n품질관리 산출물입니다.\n검사증적을 확인합니다.\n',encoding='utf8');self.p={'schema':'apex61-reference-project-v1','scope':'UNLOCKED_REFERENCE_ONLY','network':'OFFLINE','sources':['source.txt']}
 def tearDown(self):self.t.cleanup()
 def test_source_literal(self):
  inv=source_map(self.r,self.p);pl=plan_literal(inv,self.p);self.assertEqual(len(pl['slides']),1);self.assertEqual(len(pl['trace']),3);self.assertEqual(classify(inv)['profile_hint'],'management')
 def test_explicit_roundtrip(self):
  inv=source_map(self.r,self.p);p=plan_literal(inv,self.p);self.assertEqual(plan_explicit(inv,p)['trace'],p['trace'])
 def test_source_changed(self):
  inv=source_map(self.r,self.p);self.f.write_text('changed');self.assertRaises(ValueError,verify_sources,self.r,inv)
 def test_scope(self):
  self.p['scope']='PREMIUM';self.assertRaises(ValueError,source_map,self.r,self.p)
 def test_external(self):
  self.p['network']='ONLINE';self.assertRaises(ValueError,source_map,self.r,self.p)
 def test_literal_dot(self):
  self.f.write_text('기획·설계');self.assertRaises(ValueError,plan_literal,source_map(self.r,self.p),self.p)
 def test_unreviewed_rewrite(self):
  inv=source_map(self.r,self.p);p=plan_literal(inv,self.p);p['slides'][0]['body'][0]['text']='임의 내용';self.assertRaises(ValueError,plan_explicit,inv,p)
 def test_chart_dynamic(self):
  c=chart_contract({'categories':['A','B'],'values':[1.5,2.7],'unit':'억원','major_unit':.5});self.assertGreater(c['max'],2.7);self.assertEqual(c['major_unit'],.5);self.assertIn('억원',c['number_format'])
 def test_chart_clipping(self):self.assertRaises(ValueError,chart_contract,{'categories':['A'],'values':[200],'max':100})
 def test_chart_negative(self):self.assertRaises(ValueError,chart_contract,{'categories':['A'],'values':[-1]})
 def test_chart_duplicate(self):self.assertRaises(ValueError,chart_contract,{'categories':['A','A'],'values':[1,2]})
 def test_chart_tick_abuse(self):self.assertRaises(ValueError,chart_contract,{'categories':['A'],'values':[100],'major_unit':.0001})
 def test_g10_escape(self):
  d={'slide_count':1,'slides':[{'slide':1,'source':'S','layout':'L','claim':'C','visual_anchor':'A'}],'artifacts':{k:{'path':str(self.f),'sha256':sha(self.f)} for k in ('pptx','html','pdf')}};r=audit(d,self.r);self.assertEqual(r['verdict'],'BLOCKED');self.assertEqual(len(r['errors']),3)
 def test_hwp_resource_ledger(self):
  from test_apex57 import fixture
  from apex61_hancom_resources import ledger
  p=self.r/'test.hwp';p.write_bytes(fixture());l=ledger(p);self.assertEqual({x['locator'] for x in l['members']},{'FileHeader','BodyText/Section0'});self.assertFalse(l['native_layout_verified']);self.assertEqual(l['source_sha256'],sha(p))
 def test_hwpx_resource_ledger(self):
  from test_apex58 import fixture
  from apex61_hancom_resources import ledger
  from PIL import Image
  import io
  b=io.BytesIO();Image.new('RGB',(32,16)).save(b,format='PNG');p=fixture(self.r/'a.hwpx',extra={'BinData/image1.png':b.getvalue(),'Scripts/test.js':'never execute'});l=ledger(p);r=next(x for x in l['members'] if x['locator']=='BinData/image1.png');self.assertEqual(r['raster']['width'],32);self.assertIn('Contents/section0.xml',l['xml_tag_inventory']);self.assertTrue(next(x for x in l['members'] if x['kind']=='script')['review_required'])

"""Regression: PDF pixels, fixture refusal, source revision diff and semantic thresholds."""
import copy,tempfile,unittest
from pathlib import Path
import fitz
from PIL import Image
from apex56_integrity import sha
from apex56_visual_qa import scan
from apex63_release import verify_pdf_screen,reject_fixture_records
from apex64_source_diff import compare
from apex58_patterns import compile_deck
from test_apex58 import pattern_fixture
from apex_platform import symlink_or_simulated

class ReplayTests(unittest.TestCase):
 def setUp(self):
  self.t=tempfile.TemporaryDirectory();self.r=Path(self.t.name);self.p=self.r/'actual.pdf'
  with fitz.open() as d:
   page=d.new_page(width=960,height=540);page.insert_text((100,120),'Original source 42',fontsize=24);d.save(self.p)
  self.v=scan(self.p,self.r/'screens')
 def tearDown(self):self.t.cleanup()
 def test_actual_pixels(self):self.assertEqual(verify_pdf_screen(self.p,self.v,self.r)['pages'],1)
 def test_unrelated_rehashed_image(self):
  v=copy.deepcopy(self.v);f=Path(v['pages'][0]['image']);Image.new('RGB',(1440,810),'white').save(f);v['pages'][0]['sha256']=sha(f)
  self.assertRaisesRegex(ValueError,'pixels',verify_pdf_screen,self.p,v,self.r)
 def test_fingerprint_forgery(self):
  v=copy.deepcopy(self.v);v['pages'][0]['fingerprint']='0'*256;self.assertRaisesRegex(ValueError,'metadata',verify_pdf_screen,self.p,v,self.r)
 def test_deleted_warnings(self):
  v=copy.deepcopy(self.v);v['warnings']=[{'type':'fabricated'}];self.assertRaisesRegex(ValueError,'risk inventory',verify_pdf_screen,self.p,v,self.r)
 def test_symlink_image(self):
  v=copy.deepcopy(self.v);link=self.r/'link.png'
  with symlink_or_simulated(link,Path(v['pages'][0]['image'])):
   v['pages'][0]['image']=str(link);self.assertRaisesRegex(ValueError,'symlink',verify_pdf_screen,self.p,v,self.r)
 def test_explicit_fixture(self):self.assertRaises(ValueError,reject_fixture_records,[{'assets':[{'fixture_only':True}]}])
 def test_ordinary_record(self):reject_fixture_records([{'status':'PASS','fixture_only':False}])

class SourceDiffTests(unittest.TestCase):
 def setUp(self):self.t=tempfile.TemporaryDirectory();self.r=Path(self.t.name);(self.r/'a.txt').write_text('요구사항 42건\n기존 정책',encoding='utf8');(self.r/'b.txt').write_text('요구사항 43건\n기존 정책\n신규 조건',encoding='utf8')
 def tearDown(self):self.t.cleanup()
 def test_revision(self):
  v=compare(self.r,'a.txt','b.txt');self.assertEqual(v['counts'],{'CHANGED':1,'SAME_EXTRACTED_UNIT':1,'ADDED':1});self.assertTrue(v['rows'][0]['numeric_change']);self.assertTrue(all(x['requires_trace_review'] for x in v['rows']));self.assertFalse(v['automatic_remap'])
 def test_unchanged(self):
  (self.r/'b.txt').write_bytes((self.r/'a.txt').read_bytes());v=compare(self.r,'a.txt','b.txt');self.assertEqual(v['status'],'IDENTICAL_FILE_BYTES');self.assertTrue(all(x['requires_trace_review'] for x in v['rows']))
 def test_same_path(self):self.assertRaises(ValueError,compare,self.r,'a.txt','a.txt')
 def test_removed(self):self.assertEqual(compare(self.r,'b.txt','a.txt')['counts']['REMOVED'],1)
 def test_symlink(self):
  with symlink_or_simulated(self.r/'l.txt',self.r/'b.txt'):
   self.assertRaises(ValueError,compare,self.r,'a.txt','l.txt')
 def test_unknown_format(self):
  (self.r/'b.unknown').write_text('a');self.assertRaises(ValueError,compare,self.r,'a.txt','b.unknown')
 def test_thresholds(self):
  p=pattern_fixture('P46');a,b,c,d=p['bounds'];p['thresholds']=[a+(b-a)*.25,c+(d-c)*.75];s=compile_deck({'schema':'apex-pattern-brief-v1','slides':[p]},self.r);self.assertTrue(any(e.get('text')==format(p['thresholds'][0],'.9g') for e in s['slides'][0]['elements']));p['thresholds']=[b,d];self.assertRaises(ValueError,compile_deck,{'schema':'apex-pattern-brief-v1','slides':[p]},self.r)

class AcceptanceTests(unittest.TestCase):
 def setUp(self):
  from apex64_acceptance import REQUIRED
  self.t=tempfile.TemporaryDirectory();self.r=Path(self.t.name);self.f=self.r/'test.txt';self.f.write_text('actual test record');self.reg={'schema':'apex-v6-acceptance-register-v1','items':[{'id':i,'state':'PARTIAL','scope':'test','requirement':'test','acceptance':'test','remaining':'external','observed':'fixture','evidence':[]} for i in sorted(REQUIRED)]}
 def tearDown(self):self.t.cleanup()
 def test_full_inventory_never_autoapproves(self):
  from apex64_acceptance import validate
  v=validate(self.reg,self.r);self.assertFalse(v['errors']);self.assertFalse(v['formal_release_eligible']);self.assertEqual(len(v['unresolved_ids']),133)
 def test_missing_item(self):
  from apex64_acceptance import validate
  self.reg['items'].pop();self.assertTrue(validate(self.reg,self.r)['errors'])
 def test_duplicate_id(self):
  from apex64_acceptance import validate
  self.reg['items'].append(self.reg['items'][0]);self.assertTrue(validate(self.reg,self.r)['errors'])
 def test_checked_without_evidence(self):
  from apex64_acceptance import validate
  self.reg['items'][0]['state']='VERIFIED_SCOPE';self.assertTrue(validate(self.reg,self.r)['errors'])
 def test_hash_mutation(self):
  from apex64_acceptance import validate
  self.reg['items'][0].update(state='VERIFIED_SCOPE',evidence=[{'path':self.f.name,'sha256':sha(self.f)}]);self.assertFalse(validate(self.reg,self.r)['errors']);self.f.write_text('mutated');self.assertTrue(validate(self.reg,self.r)['errors'])

if __name__=='__main__':unittest.main(verbosity=2)

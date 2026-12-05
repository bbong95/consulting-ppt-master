"""Real unlocked premium adapter tests. Model UNKNOWN fixture is not production approval."""
import unittest, shutil, copy
from pptx import Presentation
from pptx.util import Inches
from PIL import Image
from apex56_integrity import load,save,sha
from apex66_premium_gate import build_contract, candidate_pixels, ordered_scene, verify_contract, check_browser
from apex63_release import fresh_layer_browser

class UnlockedPremiumTests(unittest.TestCase):
 @classmethod
 def setUpClass(cls):
  from test_apex65 import PremiumReplayTests
  cls.fixture=PremiumReplayTests;cls.fixture.setUpClass();f=cls.fixture
  cls.root=f.root;cls.bp=f.bp;cls.candidates=f.candidates;cls.selection=f.sel;cls.ppt=f.ppt;cls.raw=f.raw;cls.html=f.html;cls.pdf=f.out/'selected_REVIEW_ONLY.pdf'
  cls.context={'brief':cls.bp,'candidates':cls.candidates,'selection':cls.selection,'raw_html':cls.raw}
  cls.manifest=build_contract(cls.bp,cls.candidates,cls.selection,cls.ppt,cls.html,cls.raw,cls.pdf)
  cls.files={k:cls.root/(k+'.json') for k in ('g8','g9')}
  for k,p in cls.files.items():save(p,cls.manifest[k])
 @classmethod
 def tearDownClass(cls):cls.fixture.tearDownClass()
 def test_real_adapter(self):
  self.assertEqual(self.manifest['status'],'PREMIUM_GATE_WORKORDER_ONLY');self.assertEqual(self.manifest['g8']['candidate_pages'],3);self.assertEqual(len(self.manifest['g8']['pages']),1);self.assertEqual(self.manifest['g8']['model_unverified_slides'],[1]);self.assertFalse(self.manifest['release_eligible'])
 def test_candidate_pixels_replaced_and_rehashed(self):
  d=self.root/'fake-candidates';shutil.copytree(self.candidates,d);r=load(d/'refinement-report.json');row=r['candidates'][0];p=d/row['render_file']
  with Image.open(p) as im:size=im.size
  Image.new('RGB',size,'white').save(p);row['sha256']=sha(p);save(d/'refinement-report.json',r)
  with self.assertRaisesRegex(ValueError,'not actual PDF page'):candidate_pixels(d,self.bp)
 def test_wrong_manifest(self):
  p=self.root/'bad-g9.json';m=copy.deepcopy(self.manifest['g9']);m['pages'][0]['art_windows']=[];save(p,m)
  with self.assertRaisesRegex(ValueError,'premium manifest'):verify_contract({'g8':self.files['g8'],'g9':p},self.context,self.ppt,self.html,self.pdf)
 def test_exact_manifests(self):
  self.assertEqual(verify_contract(self.files,self.context,self.ppt,self.html,self.pdf),self.manifest)
 def test_shifted_object(self):
  p=self.root/'shifted.pptx';d=Presentation(self.ppt);d.slides[0].shapes[-1].left+=Inches(.2);d.save(p)
  with self.assertRaisesRegex(ValueError,'geometry'):ordered_scene(p,self.raw)
 def test_changed_layer_order(self):
  p=self.root/'reordered.pptx';d=Presentation(self.ppt);x=d.slides[0].shapes[0]._element;x.getparent().append(x);d.save(p)
  with self.assertRaisesRegex(ValueError,'order'):ordered_scene(p,self.raw)
 def test_candidate_page_mapping(self):
  d=self.root/'bad-mapping';shutil.copytree(self.candidates,d);r=load(d/'refinement-report.json');r['candidates'][0]['page']=2;save(d/'refinement-report.json',r)
  with self.assertRaisesRegex(ValueError,'mapping'):candidate_pixels(d,self.bp)
 def test_direct_browser_required(self):
  r=fresh_layer_browser(self.html,self.root/'browser-diagnostic.json',content_only=True);self.assertFalse(r['file_direct_open']);self.assertEqual(r['status'],'CONTENT_LOAD_SCREEN_ONLY',r)
  with self.assertRaisesRegex(ValueError,'actual direct'):check_browser(r,1)
 def test_locked_route_rejected(self):
  m=load(self.bp);m['template_lock']=True;p=self.root/'locked.json';save(p,m)
  with self.assertRaisesRegex(ValueError,'locked template'):build_contract(p,self.candidates,self.selection,self.ppt,self.html,self.raw,self.pdf)

class RetryAndRegisterTests(unittest.TestCase):
 def test_failed_gate_preserves_evidence_and_allows_new_attempt(self):
  import tempfile
  from pathlib import Path
  from apex57_pipeline import archive_failed_gate_attempt
  with tempfile.TemporaryDirectory() as d:
   root=Path(d);(root/'gates').mkdir();(root/'gates/report.json').write_text('first failed proof');r=archive_failed_gate_attempt(root,{'status':'BLOCKED'});self.assertFalse((root/'gates').exists());self.assertEqual((root/r['failed_gate_attempt']/'report.json').read_text(),'first failed proof')
   (root/'gates').mkdir();(root/'gates/report.json').write_text('second failed proof');s=archive_failed_gate_attempt(root,{'status':'BLOCKED'});self.assertNotEqual(r['failed_gate_attempt'],s['failed_gate_attempt']);self.assertTrue((root/r['failed_gate_attempt']/'report.json').exists())
 def test_successful_gate_not_archived(self):
  import tempfile
  from pathlib import Path
  from apex57_pipeline import archive_failed_gate_attempt
  with tempfile.TemporaryDirectory() as d:
   root=Path(d);(root/'gates').mkdir();self.assertEqual(archive_failed_gate_attempt(root,{'status':'RELEASE_REVIEW_REQUIRED'}),{'status':'RELEASE_REVIEW_REQUIRED'});self.assertTrue((root/'gates').is_dir())
 def test_rc7_requires_complete_register(self):
  import tempfile
  from pathlib import Path
  from apex64_acceptance import validate,REQUIRED_RC7
  with tempfile.TemporaryDirectory() as d:
   rows=[{'id':i,'requirement':'fixture','scope':'fixture','acceptance':'fixture','remaining':'fixture','observed':'fixture','state':'PARTIAL','evidence':[]} for i in sorted(REQUIRED_RC7)];r={'schema':'apex-v6-acceptance-register-v3','version':'6.0.0-rc.7','items':rows};self.assertEqual(len(rows),163);self.assertFalse(validate(r,Path(d))['errors']);r['items']=rows[:-1];self.assertTrue(validate(r,Path(d))['errors']);r['items']=rows;r['schema']='apex-v6-acceptance-register-v2';self.assertTrue(validate(r,Path(d))['errors'])

if __name__=='__main__':unittest.main(verbosity=2)

import tempfile,unittest
from pathlib import Path
from PIL import Image
from evidence_v52 import digest
from art_workorder_v54 import intake
class TestArt(unittest.TestCase):
 def setUp(self):
    self.tmp=tempfile.TemporaryDirectory();self.p=Path(self.tmp.name);Image.new('RGB',(640,640),'white').save(self.p/'art.png');self.o={'requested_model':'test-model','generation_brief':'text-free asset','visual_subjects':[{'subject':'test'}],'revision_limit':3};self.r=dict(file='art.png',sha256=digest(self.p/'art.png'),tool='synthetic fixture',generation_id='synthetic-fixture',reviewer='test',review='ACCEPT',critique='synthetic',confirmed_model='UNKNOWN',anchor_review='PASS')
 def tearDown(self):self.tmp.cleanup()
 def test_unknown_model_blocks(self):self.assertEqual(intake(self.o,self.r,self.p)['status'],'BLOCKED_MODEL_OR_ANCHOR_UNVERIFIED')
 def test_rejected_revision(self):self.r.update(review='REJECT',attempt=1);self.assertEqual(intake(self.o,self.r,self.p)['status'],'REVISE_WITH_HOST')
 def test_revision_limit(self):self.r.update(review='REJECT',attempt=3);self.assertEqual(intake(self.o,self.r,self.p)['status'],'BLOCKED_REVISION_LIMIT')
 def test_wrong_hash(self):self.r['sha256']='0'*64;self.assertRaises(ValueError,intake,self.o,self.r,self.p)
if __name__=='__main__':unittest.main(verbosity=2)

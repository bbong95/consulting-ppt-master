"""Regression fixtures only. A synthetic image record is not evidence of actual generation."""
import copy,json,os,tempfile,unittest,subprocess,sys
from pathlib import Path
from PIL import Image
from premium_v55 import preflight,plan_check,prepare,build,audit_outputs,check_asset,MODEL,sha_bytes
from typography_v55 import WEIGHTS,weight_for,language,preflight_fonts
from evidence_v52 import digest
from pptx import Presentation
from pptx.util import Inches

class PremiumTests(unittest.TestCase):
    def setUp(self):
        self.tmp=tempfile.TemporaryDirectory();self.root=Path(self.tmp.name)
        f=self.root/'source.txt';f.write_text('Synthetic test source: two concepts are intentionally presented for comparison.',encoding='utf8')
        ev={'id':'T1','file':f.name,'sha256':digest(f),'locator':{'kind':'line','index':1},'quote':f.read_text()}
        self.spec={'title':'Two concepts for comparison','decision':'How to compare the concepts?','conclusion':'Comparison only','layout':'feature','asset':'hero','asset_caption':'Synthetic illustration, not a real system','image_intent':'Illustrate two concepts','evidence_ids':['T1'],'claims':[{'text':'Test concept only','status':'example','evidence_ids':['T1']}], 'items':[{'title':'Concept A','detail':'Example A','anchor':[.25,.3],'evidence_ids':['T1']},{'title':'Concept B','detail':'Example B','anchor':[.75,.7],'evidence_ids':['T1']}], 'visual':{'role':'visual_explainer','mode':'generated','relationship':'comparison','focal_message':'Compare two concepts','design_reason':'Image identifies two named concepts','motion_intent':'Reveal two anchors','information_zone':[.55,.2,.4,.6],'art_zone':[.04,.2,.45,.6],'asset_key':'hero'}}
        self.b={'title':'Synthetic test','evidence':[ev],'slides':[self.spec],'assets':{}}
    def tearDown(self):self.tmp.cleanup()
    def bind(self):
        # Intentionally synthetic input; UNKNOWN model and test provenance only.
        f=self.root/'fixture.png';Image.new('RGB',(768,640),'#345678').save(f)
        r={'tool':'SYNTHETIC_TEST_ONLY','generation_id':'TEST-ONLY','requested_model':MODEL,'confirmed_model':'UNKNOWN','model_confirmation_basis':'Fixture, no actual generation','reviewer':'unittest','critique':'Synthetic fixture only','visual_role':'test fixture','image_sha256':digest(f),'review':'ACCEPT','anchor_review':'PASS','text_free_review':'PASS'}
        rp=self.root/'record.json';rp.write_text(json.dumps(r));self.b['assets']['hero']={'path':f.name,'sha256':digest(f),'source':'synthetic fixture','role':'test fixture','generation_record':rp.name,'generation_record_sha256':digest(rp)}
        return f,rp
    def test_missing_image_blocks(self):self.assertEqual(preflight(self.b,self.root)['status'],'WAITING_FOR_ACTUAL_IMAGE_GENERATION')
    def test_no_deck_written_on_missing_image(self):
        bp=self.root/'brief.json';bp.write_text(json.dumps(self.b));out=self.root/'out';r=build(bp,out);self.assertEqual(r['status'],'WAITING_FOR_ACTUAL_IMAGE_GENERATION');self.assertFalse(out.exists())
    def test_workorder_generated(self):
        bp=self.root/'brief.json';bp.write_text(json.dumps(self.b));r=prepare(bp,self.root/'report.json');self.assertEqual(len(r['host_image_orders']),1);self.assertIsNone(r['host_image_orders'][0]['requested_model']);self.assertEqual(r['host_image_orders'][0]['status'],'ROUTING_REQUIRED')
    def test_missing_visual_plan(self):
        del self.spec['visual'];self.assertEqual(preflight(self.b,self.root)['status'],'BLOCKED_PLAN')
    def test_mandatory_role_native_bypass(self):
        self.spec['visual'].update(mode='native',native_reason='test',native_relation='test');self.assertEqual(preflight(self.b,self.root)['status'],'BLOCKED_PLAN')
    def test_source_hash_mismatch(self):
        self.b['evidence'][0]['sha256']='0'*64;self.assertEqual(preflight(self.b,self.root)['status'],'BLOCKED_PLAN')
    def test_unknown_model_not_certified(self):
        self.bind();r=preflight(self.b,self.root);self.assertEqual(r['status'],'INTERNAL_BUILD_ALLOWED');self.assertEqual(r['model_unverified_slides'],[1])
    def test_asset_hash_changed(self):
        f,r=self.bind();f.write_bytes(b'bad');self.assertEqual(preflight(self.b,self.root)['status'],'WAITING_FOR_ACTUAL_IMAGE_GENERATION')
    def test_record_hash_changed(self):
        f,r=self.bind();r.write_text('{}');self.assertEqual(preflight(self.b,self.root)['status'],'WAITING_FOR_ACTUAL_IMAGE_GENERATION')
    def test_bad_anchor(self):
        self.spec['items'][0]['anchor']=[2,0];self.assertEqual(preflight(self.b,self.root)['status'],'BLOCKED_PLAN')
    def test_duplicate_asset_key(self):
        self.b['slides']=[self.spec,copy.deepcopy(self.spec)];self.assertEqual(preflight(self.b,self.root)['status'],'BLOCKED_PLAN')
    def test_empty_art_deck_rejected(self):
        p=Presentation();p.slides.add_slide(p.slide_layouts[6]);out=self.root/'noart.pptx';p.save(out);r=audit_outputs(out);self.assertEqual(r['status'],'BLOCKED');self.assertEqual(r['picture_count'],0)
    def test_image_presence_does_not_pass_without_plan(self):
        f,_=self.bind();p=Presentation();s=p.slides.add_slide(p.slide_layouts[6]);s.shapes.add_picture(str(f),0,0,Inches(6),Inches(5));out=self.root/'art.pptx';p.save(out);r=audit_outputs(out);self.assertEqual(r['status'],'BLOCKED');self.assertEqual(r['picture_count'],1)
    def test_font_roles(self):
        self.assertEqual(len(WEIGHTS),7);self.assertEqual(weight_for(54,True,'hero'),900);self.assertEqual(weight_for(10,False,'source'),300);self.assertEqual(weight_for(42,False,'display_accent'),100);self.assertEqual(language('日本語の説明'),'ja');self.assertEqual(language('한국어 English'),'ko')
    def test_missing_fonts_blocks(self):self.assertEqual(preflight_fonts(str(self.root))['status'],'BLOCKED_FONT_FILES')
    def test_font_preflight_blocks_build(self):
        self.bind();bp=self.root/'brief.json';bp.write_text(json.dumps(self.b));out=self.root/'out';old=os.environ.get('APEX_PRETENDARD_DIR');os.environ['APEX_PRETENDARD_DIR']=str(self.root)
        try:r=build(bp,out);self.assertEqual(r['status'],'BLOCKED_FONT_FILES');self.assertFalse(out.exists())
        finally:
            if old is None:os.environ.pop('APEX_PRETENDARD_DIR',None)
            else:os.environ['APEX_PRETENDARD_DIR']=old
    def test_guard_blocks_unqualified_cli(self):
        script=Path(__file__).with_name('refine_v54.py');r=subprocess.run([sys.executable,str(script),'--help'],capture_output=True,text=True);self.assertNotEqual(r.returncode,0);self.assertIn('BLOCKED',r.stderr)

if __name__=='__main__':unittest.main(verbosity=2)

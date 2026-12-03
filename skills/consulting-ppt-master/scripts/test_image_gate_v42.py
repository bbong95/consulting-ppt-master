import base64, tempfile, unittest, copy
from pathlib import Path
from PIL import Image
from pptx import Presentation
from pptx.util import Inches
from image_gate_v42 import evaluate,sha
class TestImageGate(unittest.TestCase):
 def setUp(self):
  self.tmp=tempfile.TemporaryDirectory();self.root=Path(self.tmp.name);p=Presentation();assets=[];html=[]
  def info(f):return {'path':f.name,'sha256':sha(f)}
  for i,col in enumerate(['red','green','blue'],1):
   f=self.root/f'{i}.png';Image.new('RGB',(800,600),col).save(f);s=p.slides.add_slide(p.slide_layouts[6]);s.shapes.add_picture(str(f),Inches(1),Inches(1));html.append('data:image/png;base64,'+base64.b64encode(f.read_bytes()).decode());a=info(f);a['pixels']=[800,600];assets.append(dict(asset_id=str(i),generation_id='fixture-'+str(i),tool='fixture',requested_model='gpt-image-2.5-sunburst',verified_model='gpt-image-2.5-sunburst',model_evidence='fixture only',original=a,derived=a,slides=[i],visual_review='PASS',review_evidence='fixture',role='fixture',transformation='none'))
  f=self.root/'a.pptx';p.save(f);g=self.root/'a.html';g.write_text('" "'.join(html));self.m=dict(schema='apex-image-v4.2',pptx=info(f),html=info(g),html_required=True,image_core_slides=[1,2,3],assets=assets)
 def tearDown(self):self.tmp.cleanup()
 def test_positive(self):self.assertEqual(evaluate(self.m,self.root)['status'],'RELEASE_ELIGIBLE')
 def test_unknown_model(self):self.m['assets'][0]['verified_model']='UNKNOWN';self.assertEqual(evaluate(self.m,self.root)['status'],'BLOCKED')
 def test_wrong_slide(self):self.m['assets'][0]['slides']=[2];self.assertEqual(evaluate(self.m,self.root)['status'],'BLOCKED')
 def test_duplicate(self):self.m['assets'][1]['derived']=self.m['assets'][0]['derived'];self.assertEqual(evaluate(self.m,self.root)['status'],'BLOCKED')
 def test_review(self):self.m['assets'][0]['visual_review']='UNKNOWN';self.assertEqual(evaluate(self.m,self.root)['status'],'BLOCKED')
 def test_hash(self):self.m['assets'][0]['original']['sha256']='0'*64;self.assertEqual(evaluate(self.m,self.root)['status'],'BLOCKED')
if __name__=='__main__':unittest.main(verbosity=2)

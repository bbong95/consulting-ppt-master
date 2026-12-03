import unittest,tempfile
from pathlib import Path
from PIL import Image
from composition_gate_v50 import evaluate,ratio,lum,validate_window
class Tests(unittest.TestCase):
 def test_contrast(self):self.assertAlmostEqual(float(ratio(lum((0,0,0)),lum((255,255,255)))),21)
 def test_window(self):self.assertTrue(validate_window({'x':0,'y':0,'w':100,'h':100},1280,720));self.assertFalse(validate_window({'x':1250,'y':0,'w':100,'h':100},1280,720))
 def test_missing_review_blocks(self):
  with tempfile.TemporaryDirectory() as td:
   p=Path(td);Image.new('RGB',(1280,720),'#071B36').save(p/'bg.jpg');m={'assets':{'a':'bg.jpg'},'composition':[{'slide':1,'art_windows':[{'x':0,'y':0,'w':1280,'h':720}]}],'slides':[{'elements':[{'type':'img','id':'artwork','asset':'a','x':0,'y':0,'w':13.333,'h':7.5},{'type':'text','id':'t','x':1,'y':1,'w':2,'h':1,'text':'Title','color':'FFFFFF','size':20}]}]};r=evaluate(m,p);self.assertEqual(r['structure'],'PASS');self.assertEqual(r['verdict'],'BLOCKED');self.assertFalse(r['contrast_overlap_review_flags']);m['slides'][0]['elements'][1]['color']='071B36';r=evaluate(m,p);self.assertTrue(r['contrast_overlap_review_flags'])
if __name__=='__main__':unittest.main()

"""V5.9 strict reference-engine regression. All fixtures are synthetic unless separately reported."""
import unittest,tempfile,copy,zipfile,json,shutil
from pathlib import Path
from apex56_integrity import save,sha,inventory,safe_zip
from apex56_charts import contrast,label_color,compile as marks
from apex59_layout import layout,score
from apex58_patterns import compile_deck
from test_apex58 import pattern_fixture
from apex56_scene import render,validate_scene
from apex59_scene_contract import audit
from test_apex56_scene import chart
from pptx import Presentation
from pptx.util import Inches
class V59(unittest.TestCase):
 def setUp(self):self.t=tempfile.TemporaryDirectory();self.r=Path(self.t.name)
 def tearDown(self):self.t.cleanup()
 def spec(self,patterns=('P31',)):
  p=self.r/'scene.json';save(p,compile_deck({'schema':'apex-pattern-brief-v1','slides':[pattern_fixture(k) for k in patterns]},self.r));return p
 def outputs(self,patterns=('P31',)):
  p=self.spec(patterns);o=self.r/'out';r=render(p,o);self.assertNotEqual(r['status'],'BLOCKED',(o/'scene-object-audit.json').read_text());return p,o/'scene_REVIEW_ONLY.pptx',o/'scene_REVIEW_ONLY_ux.html'
 def test_contrast(self):
  for i in range(256):
   c='#%02X%02X%02X'%(i,i,i);self.assertGreaterEqual(contrast(c,label_color(c)),4.5)
 def test_layout_reduces_crossings(self):
  groups={0:[{'id':'a'},{'id':'b'}],1:[{'id':'c'},{'id':'d'}]};edges=[{'from':'a','to':'d'},{'from':'b','to':'c'}];r=layout(groups,edges,'vertical');self.assertEqual(r['baseline'][1],1);self.assertEqual(r['score'][1],0);self.assertEqual(set(r['boxes']),{'a','b','c','d'})
 def test_layout_is_deterministic(self):
  g={0:[{'id':'a'}],1:[{'id':'b'},{'id':'c'}]};e=[{'from':'a','to':'b'},{'from':'a','to':'c'}];self.assertEqual(layout(g,e),layout(g,e))
 def test_shared_axis(self):
  p=pattern_fixture('P40');p['charts'][1]['series'][0]['values']=[-20,10,80];s=compile_deck({'schema':'apex-pattern-brief-v1','slides':[p]},self.r);cs=[e['chart'] for e in s['slides'][0]['elements'] if e['type']=='chart'];self.assertEqual([c['shared_domain'] for c in cs],[[-20,80],[-20,80]])
 def test_invalid_shared_axis(self):
  c=chart('line');c['shared_domain']=[0,20];self.assertRaises(ValueError,marks,c)
 def test_source_alias(self):
  (self.r/'a.txt').write_text('test');r=inventory(self.r,['a.txt','./a.txt']);self.assertTrue(r['blockers'])
 def test_zip_traversal(self):
  p=self.r/'bad.zip';
  with zipfile.ZipFile(p,'w') as z:z.writestr('../bad','bad')
  self.assertRaises(ValueError,safe_zip,p)
 def test_line_bounds(self):
  p=self.spec();s=json.loads(p.read_text());e=next(e for e in s['slides'][0]['elements'] if e['type']=='line');e['x2']=1290;self.assertRaises(ValueError,validate_scene,s,self.r)
 def test_native_scatter_and_graph(self):
  p,ppt,html=self.outputs(('P37','P04'));r=audit(p,ppt,html);self.assertFalse(r['errors'],r['errors'])
 def test_geometry_tamper(self):
  p,ppt,html=self.outputs();prs=Presentation(ppt);x=next(s for s in prs.slides[0].shapes if s.has_text_frame and s.text);x.left+=Inches(.3);prs.save(ppt);self.assertTrue(any('geometry mismatch' in e for e in audit(p,ppt,html)['errors']))
 def test_html_tamper(self):
  p,ppt,html=self.outputs();s=html.read_text();self.assertIn('data-id=',s);html.write_text(s.replace('data-id=','data-evil=',1));self.assertTrue(any('HTML payload mismatch' in e for e in audit(p,ppt,html)['errors']))
 def test_extra_hidden_object(self):
  p,ppt,html=self.outputs();prs=Presentation(ppt);prs.slides[0].shapes.add_textbox(0,0,100,100).text='unexpected';prs.save(ppt);self.assertTrue(any('object inventory mismatch' in e for e in audit(p,ppt,html)['errors']))
 def test_lucian_navigation(self):
  from playwright.sync_api import sync_playwright
  p,ppt,h=self.outputs(('P01','P02','P03','P04'))
  with sync_playwright() as pw:
   browser=pw.chromium.launch(executable_path='/usr/bin/chromium' if Path('/usr/bin/chromium').exists() else None,args=['--no-sandbox']);c=browser.new_context(offline=True,viewport={'width':375,'height':844},reduced_motion='reduce');page=c.new_page();errors=[];page.on('pageerror',lambda e:errors.append(str(e)));page.set_content(h.read_text());page.locator('#a59-section-open').click();self.assertEqual(page.locator('.u042-st').count(),4);page.locator('.u042-next').click();self.assertEqual(page.locator('#jump').input_value(),'1');self.assertEqual(page.locator('.u042-st.cur small').text_content(),'2~2');page.keyboard.press('Escape');self.assertFalse(page.locator('#a59-sections').evaluate('(e)=>e.open'));self.assertEqual(page.evaluate('document.activeElement.id'),'a59-section-open');self.assertTrue(page.evaluate('document.documentElement.scrollWidth<=innerWidth+1'));self.assertFalse(errors);c.close();browser.close()
 def test_actual_motion_timeline(self):
  from playwright.sync_api import sync_playwright
  p,ppt,h=self.outputs(('P31','P04'))
  with sync_playwright() as pw:
   browser=pw.chromium.launch(executable_path='/usr/bin/chromium' if Path('/usr/bin/chromium').exists() else None,args=['--no-sandbox']);c=browser.new_context(offline=True,viewport={'width':1280,'height':850},reduced_motion='no-preference');page=c.new_page();errors=[];page.on('pageerror',lambda e:errors.append(str(e)));page.set_content(h.read_text());self.assertGreater(page.evaluate('animations.length'),2);self.assertTrue(page.evaluate("animations.some(a=>a.effect.getKeyframes().some(k=>k.clipPath||k.strokeDashoffset))"));page.locator('#pause').click();self.assertTrue(page.evaluate('animations.every(a=>a.playState==="paused")'));page.locator('#seek').evaluate("e=>{e.value='100';e.dispatchEvent(new Event('input'))}");self.assertTrue(page.evaluate('animations.every(a=>a.currentTime>=a.effect.getComputedTiming().endTime)'));page.locator('#next').click();self.assertEqual(page.locator('#jump').input_value(),'1');self.assertEqual(page.locator('#seek').input_value(),'0');page.locator('#motion').click();self.assertEqual(page.evaluate('animations.length'),0);self.assertFalse(errors);c.close();browser.close()
 def test_hancom_batch_parse_once(self):
  from test_apex58 import fixture
  from apex58_hancom import extract
  from evidence_v52 import verify
  from unittest.mock import patch
  p=fixture(self.r/'a.hwpx');u=[x for x in extract(p) if x['kind']=='text'];ev=[{'id':str(i),'file':p.name,'sha256':sha(p),'locator':{'kind':'hancom_unit','locator':x['locator']},'quote':x['text']} for i,x in enumerate(u)];b={'evidence':ev,'slides':[]}
  with patch('apex58_hancom.extract',wraps=extract) as mock:
   self.assertFalse(verify(b,self.r)['errors']);self.assertEqual(mock.call_count,1)
 def test_preflight_not_acceptance(self):
  from apex59_preflight import inspect
  r=inspect(self.r);self.assertFalse(r['release_eligible']);self.assertTrue(r['missing_scripts']);self.assertNotIn('OPENAI_API_KEY',str(r))
if __name__=='__main__':unittest.main(verbosity=2)

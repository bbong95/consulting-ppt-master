import json,os,tempfile,unittest
from pathlib import Path
from unittest.mock import patch
from apex69_browser_controls import missing_objects,geometry,reachable
from apex69_run_lock import run_lock
from apex60_state import save_state
from apex56_integrity import load
from apex_platform import symlink_or_simulated

class Controls(unittest.TestCase):
 def test_substring_not_object(self):self.assertEqual(missing_objects(['12'],['112']),['12'])
 def test_duplicate_not_single(self):self.assertEqual(missing_objects(['12','12'],['12']),['12'])
 def test_normalized_match(self):self.assertEqual(missing_objects(['원문 문구','12'],['12','원문\n문구','다른 도표']),[])
 def test_actual_unreachable(self):
  from playwright.sync_api import sync_playwright
  with sync_playwright() as p:
   b=p.chromium.launch(executable_path='/usr/bin/chromium' if Path('/usr/bin/chromium').exists() else None,args=['--no-sandbox']);page=b.new_page(viewport={'width':390,'height':390});page.set_content('<style>body{margin:0;overflow:hidden}nav{width:390px;overflow:hidden}button{position:absolute;left:600px;top:10px}</style><svg id="view" width="100" height="100"></svg><nav><button id="outside">Outside</button></nav>');self.assertFalse(reachable(page)[0]['reachable']);b.close()
 def test_actual_scroll_reachable(self):
  from playwright.sync_api import sync_playwright
  with sync_playwright() as p:
   b=p.chromium.launch(executable_path='/usr/bin/chromium' if Path('/usr/bin/chromium').exists() else None,args=['--no-sandbox']);page=b.new_page(viewport={'width':390,'height':390});page.set_content('<style>body{margin:0}nav{width:390px;height:50px;overflow:auto}button{display:block;height:40px}</style><svg id="view" width="390" height="100"></svg><nav><button id="one">One</button><button id="two">Two</button><button id="three">Three</button></nav>');self.assertTrue(all(x['reachable'] for x in reachable(page)));b.close()
class RunLease(unittest.TestCase):
 def setUp(self):self.t=tempfile.TemporaryDirectory();self.p=Path(self.t.name)/'run'
 def tearDown(self):self.t.cleanup()
 def test_concurrent_block(self):
  with run_lock(self.p):
   with self.assertRaisesRegex(ValueError,'already locked'):
    with run_lock(self.p):pass
  with run_lock(self.p):pass
 def test_cleanup_on_exception(self):
  with self.assertRaises(RuntimeError):
   with run_lock(self.p):raise RuntimeError('fixture')
  self.assertFalse((self.p.parent/'.run.apex-run.lock').exists())
 def test_stale_lock_preserved(self):
  lock=self.p.parent/'.run.apex-run.lock';lock.write_text('stale');self.assertRaises(ValueError,lambda:run_lock(self.p).__enter__());self.assertEqual(lock.read_text(),'stale')
 def test_run_symlink(self):
  t=self.p.parent/'target';t.mkdir()
  with symlink_or_simulated(self.p,t,target_is_directory=True):
   with self.assertRaises(ValueError):
    with run_lock(self.p):pass
 def test_actual_pipeline_lock(self):
  from apex57_pipeline import advance
  with run_lock(self.p):
   with patch('apex57_pipeline.context',side_effect=AssertionError('should not run')):self.assertRaises(ValueError,advance,'fixture',self.p)
 def test_atomic_replace_failure_preserves_journal(self):
  p=self.p.parent/'state.json';save_state(p,{'stage':'A'},None)
  with patch('apex60_state.os.replace',side_effect=OSError('fixture')):self.assertRaises(OSError,save_state,p,{'stage':'B'},None)
  self.assertEqual(load(p),{'stage':'A'});self.assertFalse(list(p.parent.glob('.checkpoint-*')))
 def test_atomic_success(self):
  p=self.p.parent/'state.json';save_state(p,{'stage':'A'},None);save_state(p,{'stage':'B'},None);self.assertEqual(load(p),{'stage':'B'})
class Register(unittest.TestCase):
 def test_current_register(self):
  from apex64_acceptance import REQUIRED_RC10,validate
  CURRENT_VERSION,CURRENT_SCHEMA="6.0.0-rc.10","apex-v6-acceptance-register-v6"
  rows=[dict(id=x,state='PARTIAL',scope='s',requirement='r',acceptance='a',remaining='r',observed='o',evidence=[]) for x in sorted(REQUIRED_RC10)];r=dict(schema=CURRENT_SCHEMA,version=CURRENT_VERSION,items=rows)
  self.assertFalse(validate(r,Path('.'),CURRENT_VERSION)['errors']);r['items'].pop();self.assertTrue(validate(r,Path('.'),CURRENT_VERSION)['errors'])
if __name__=='__main__':unittest.main()

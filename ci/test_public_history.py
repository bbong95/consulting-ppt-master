import subprocess,tempfile,unittest
from pathlib import Path
from check_public_history import audit
class HistoryTests(unittest.TestCase):
    def test_removed_secret_still_detected_and_not_printed(self):
        with tempfile.TemporaryDirectory() as d:
            p=Path(d)
            def git(*a):return subprocess.check_output(['git','-C',d,*a],stderr=subprocess.DEVNULL)
            git('init');git('config','user.name','Fixture');git('config','user.email','fixture@example.invalid')
            value='gh'+'p_'+'Z'*35
            (p/'synthetic.txt').write_text(value);git('add','.');git('commit','-m','synthetic fixture')
            (p/'synthetic.txt').unlink();git('add','-A');git('commit','-m','remove fixture')
            r=audit(p);self.assertEqual(r['status'],'REVIEW_BLOCKED');self.assertGreater(r['counts']['secret_candidate_objects'],0);self.assertNotIn(value,str(r));self.assertFalse(r['formal_public_release_eligible'])
    def test_clean_history_still_requires_review(self):
        with tempfile.TemporaryDirectory() as d:
            p=Path(d)
            def git(*a):return subprocess.check_output(['git','-C',d,*a],stderr=subprocess.DEVNULL)
            git('init');git('config','user.name','Fixture');git('config','user.email','fixture@example.invalid')
            (p/'readme.txt').write_text('demo');git('add','.');git('commit','-m','initial')
            r=audit(p);self.assertEqual(r['status'],'SCAN_COMPLETE_REVIEW_REQUIRED');self.assertFalse(r['formal_public_release_eligible'])
            self.assertEqual(audit(p,1)['status'],'REVIEW_BLOCKED')
if __name__=='__main__': unittest.main()

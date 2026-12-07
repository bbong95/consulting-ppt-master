import tempfile, unittest, zipfile
from pathlib import Path
from public_package import inventory, build
class PackageTests(unittest.TestCase):
    def setUp(self):
        self.tmp=tempfile.TemporaryDirectory(); self.root=Path(self.tmp.name)/'src';self.root.mkdir();self.out=Path(self.tmp.name)/'out.zip'
        (self.root/'main.py').write_text('print("demo")');(self.root/'LICENSE').write_text('Synthetic license grant fixture');(self.root/'unknown.txt').write_text('private review');(self.root/'asset.pptx').write_bytes(b'unknown');self.m=inventory(self.root)
    def tearDown(self):self.tmp.cleanup()
    def approve(self,name):
        for e in self.m['entries']:
            if e['path']==name:e.update(decision='APPROVED_MIT',license='MIT',review_ref='synthetic approval')
    def test_default_denies(self):
        with self.assertRaises(ValueError):build(self.root,self.m,self.out)
        self.assertFalse(self.out.exists())
    def test_only_approved(self):
        self.approve('main.py');self.approve('LICENSE');r=build(self.root,self.m,self.out)
        with zipfile.ZipFile(self.out) as z:self.assertEqual(set(z.namelist()),{'main.py','LICENSE','distribution-rights.json'});self.assertIsNone(z.testzip())
        self.assertFalse(r['formal_public_release_eligible'])
    def test_changed_file(self):
        self.approve('main.py');self.approve('LICENSE');(self.root/'main.py').write_text('changed')
        with self.assertRaises(ValueError):build(self.root,self.m,self.out)
    def test_path_escape(self):
        self.m['entries'].append({'path':'../bad','decision':'PENDING'})
        with self.assertRaises(ValueError):build(self.root,self.m,self.out)
    def test_duplicate(self):
        self.m['entries'].append(dict(self.m['entries'][0]))
        with self.assertRaises(ValueError):build(self.root,self.m,self.out)
    def test_no_grant(self):
        self.approve('main.py')
        with self.assertRaises(ValueError):build(self.root,self.m,self.out)
    def test_unapproved_binary(self):
        self.approve('asset.pptx');self.approve('LICENSE')
        with self.assertRaises(ValueError):build(self.root,self.m,self.out)
if __name__=='__main__': unittest.main()

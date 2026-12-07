import unittest
from run_regression import classify, NATIVE_TESTS
class RunnerTests(unittest.TestCase):
    def record(self,n=2,skipped=(),ok=True):
        return {'tests_run':n,'skipped':list(skipped),'successful':ok}
    def test_pass(self): self.assertEqual(classify(self.record(),0,'Linux'),'PASS')
    def test_missing_record(self): self.assertEqual(classify(None,0,'Linux'),'ERROR')
    def test_zero_tests(self): self.assertEqual(classify(self.record(0),0,'Linux'),'NO_TESTS')
    def test_all_skipped(self): self.assertEqual(classify(self.record(1,[{'id':'x','reason':'y'}]),0,'Linux'),'NO_TESTS')
    def test_unknown_skip(self): self.assertEqual(classify(self.record(skipped=[{'id':'x','reason':'y'}]),0,'Linux'),'INCOMPLETE')
    def test_native_skip(self):
        r=self.record(skipped=[{'id':sorted(NATIVE_TESTS)[0],'reason':'native Windows Office host required'}]);self.assertEqual(classify(r,0,'Linux'),'HOST_BLOCKED');self.assertEqual(classify(r,0,'Windows'),'INCOMPLETE')
    def test_failure(self): self.assertEqual(classify(self.record(ok=False),1,'Linux'),'FAIL')
if __name__=='__main__': unittest.main()

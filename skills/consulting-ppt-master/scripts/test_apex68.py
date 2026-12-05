import unittest,copy
from apex68_pagination import paginate

class Pagination(unittest.TestCase):
 def setUp(self):
  self.inv={'blockers':[],'units':[{'id':f'S{i}','text':f'Text {i}','review_required':False} for i in range(7)]}
  self.plan={'slides':[{'id':'P','title':'Text 0','title_source_id':'S0','body':[{'source_id':f'S{i}','text':f'Text {i}'} for i in range(1,7)],'profile':'explicit_editorial'}],'trace':[{'source_id':f'S{i}','status':'direct','slides':[1]} for i in range(7)]}
 def test_split_exact(self):
  p,e=paginate(self.inv,self.plan,lambda s:len(s['body'])<=2);self.assertEqual(e['pages'],3);self.assertEqual([x['id'] for x in p['slides']],['P','P__part02','P__part03']);self.assertEqual(p['trace'][0]['slides'],[1,2,3]);self.assertEqual(p['trace'][6]['slides'],[3]);self.assertEqual([b for s in p['slides'] for b in s['body']],self.plan['slides'][0]['body']);self.assertFalse(e['release_eligible'])
 def test_no_mutation(self):
  p=copy.deepcopy(self.plan);paginate(self.inv,self.plan,lambda s:True,2);self.assertEqual(p,self.plan)
 def test_minimum(self):
  p,e=paginate(self.inv,self.plan,lambda s:len(s['body'])<=4);self.assertEqual([len(s['body']) for s in p['slides']],[4,2])
 def test_preserve_unsplit(self):
  p,e=paginate(self.inv,self.plan,lambda s:True);self.assertEqual(p,self.plan)
 def test_fail_single(self):self.assertRaises(ValueError,paginate,self.inv,self.plan,lambda s:False)
 def test_invalid_cap(self):self.assertRaises(ValueError,paginate,self.inv,self.plan,lambda s:True,False)
 def test_no_trace_downgrade(self):
  self.plan['slides'][0]['title']='Rewritten title';self.plan['slides'][0]['body'][0]={'source_id':'S0','text':'Text 0'};self.plan['trace'][1].update(status='excluded',slides=[],reason='excluded');self.assertRaises(ValueError,paginate,self.inv,self.plan,lambda s:len(s['body'])<=2)
 def test_original_wrong_mapping(self):
  self.plan['trace'][2].update(status='reference',slides=[],reason='reference');self.assertRaises(ValueError,paginate,self.inv,self.plan,lambda s:True)
 def test_id_collision(self):
  q=copy.deepcopy(self.plan['slides'][0]);q['id']='P__part02';self.plan['slides'].append(q)
  for t in self.plan['trace']:t['slides']=[1,2]
  self.assertRaises(ValueError,paginate,self.inv,self.plan,lambda s:len(s['body'])<=2)
 def test_partial_preserved(self):
  self.plan['slides'][0]['body'][1]['text']='Reviewed change';self.plan['trace'][2].update(status='partial',reason='reviewed',remainder='appendix detail');p,e=paginate(self.inv,self.plan,lambda s:len(s['body'])<=2);self.assertEqual(p['trace'][2]['status'],'partial');self.assertEqual(p['trace'][2]['remainder'],'appendix detail')
 def test_unknown_source(self):
  self.plan['slides'][0]['body'][2]['source_id']='FAKE';self.assertRaises(ValueError,paginate,self.inv,self.plan,lambda s:True)
 def test_noncontiguous_partition(self):
  # A simple greedy fill would choose 3 entries and get stuck; DP finds 2+4.
  def fits(s):
   ids=[x['source_id'] for x in s['body']];return ids in [['S1','S2','S3'],['S1','S2'],['S3','S4','S5','S6']]
  p,e=paginate(self.inv,self.plan,fits);self.assertEqual([len(s['body']) for s in p['slides']],[2,4])
class BrowserRequestPolicy(unittest.TestCase):
 def test_exact_primary(self):
  from apex56_browser_qa import allowed_request
  self.assertTrue(allowed_request('file:///tmp/deck.html','document','file:///tmp/deck.html',False));self.assertFalse(allowed_request('file:///tmp/other.html','document','file:///tmp/deck.html',False));self.assertFalse(allowed_request('file:///tmp/deck.html','script','file:///tmp/deck.html',False));self.assertFalse(allowed_request('file:///tmp/deck.html','document','file:///tmp/deck.html',True))
 def test_secondary_protocols(self):
  from apex56_browser_qa import allowed_request
  for u in ('file:///tmp/a.js','http://localhost/a','https://example.com/x','ftp://example.com/x','ws://localhost/x'):
   self.assertFalse(allowed_request(u,'script','file:///tmp/deck.html',False))
  for u in ('data:image/png;base64,abc','blob:null/abc','about:blank'):self.assertTrue(allowed_request(u,'image','file:///tmp/deck.html',False))
 def test_current_register(self):
  from apex64_acceptance import REQUIRED_RC9,validate
  CURRENT_SCHEMA,CURRENT_VERSION="apex-v6-acceptance-register-v5","6.0.0-rc.9"
  from pathlib import Path
  rows=[dict(id=x,state='PARTIAL',scope='scope',requirement='r',acceptance='a',remaining='r',observed='o',evidence=[]) for x in sorted(REQUIRED_RC9)]
  r=dict(schema=CURRENT_SCHEMA,version=CURRENT_VERSION,items=rows);self.assertFalse(validate(r,Path('.'),CURRENT_VERSION)['errors']);r['items'].pop();self.assertTrue(validate(r,Path('.'),CURRENT_VERSION)['errors'])
if __name__=='__main__':unittest.main()

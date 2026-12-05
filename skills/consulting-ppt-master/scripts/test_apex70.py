"""Provider transport fixtures only, never evidence of live model execution."""
import base64,copy,io,json,tempfile,unittest
from datetime import date
from pathlib import Path
from PIL import Image
from apex70_models import route,validate_policy,digest,generation_record,vision_order,verify_vision,bind_g7,HOST_AUTO
from apex70_provider import generate,critique
from apex56_integrity import sha,save,load

def entry(p,m,role,tool,q,s,available=True,stable=True):
    docs={'openai':'https://developers.openai.com/api/docs/models','google':'https://ai.google.dev/gemini-api/docs/models','anthropic':'https://platform.claude.com/docs/en/models/overview','other':'https://example.com/models'}
    return dict(provider=p,model=m,role=role,tool=tool,quality_rank=q,speed_rank=s,available=available,stable=stable,availability_basis='synthetic transport test only',official_doc=docs[p])
def inventory():
    return {'schema':'apex-host-capabilities-v1','as_of':'2026-12-05','models':[
      entry('openai','gpt-image-2.6-sunburst','image_generation','openai.images',100,50),entry('openai','gpt-image-2.6-flare','image_generation','openai.images',90,100),entry('openai','gpt-image-2.5-sunburst','image_generation','openai.images',80,55),entry('openai','gpt-6.2-astra','vision_review','openai.responses',100,50),entry('google','gemini-3-pro-image','image_generation','google.generateContent',100,50),entry('google','gemini-3.1-flash-image','image_generation','google.generateContent',90,100),entry('google','gemini-3.6-flash','vision_review','google.generateContent',95,90),entry('anthropic','claude-opus-5-5','vision_review','anthropic.messages',100,50)]}
def chosen(p='openai',allowed=None,**kwargs):return route(inventory(),p,allowed or [p],**kwargs)
def record(p):
    g=p['generation'];return dict(provider=g['provider'],tool=g['tool'],requested_model=g['model'],confirmed_model=g['model'],model_policy_sha256=digest(p),generation_id='fixture-gen',model_confirmation_basis='synthetic shape test only',provider_response_sha256='a'*64)
class Router(unittest.TestCase):
    def test_openai_quality(self):self.assertEqual(chosen()['generation']['model'],'gpt-image-2.6-sunburst')
    def test_openai_speed(self):self.assertEqual(chosen(purpose='speed')['generation']['model'],'gpt-image-2.6-flare')
    def test_google_quality(self):self.assertEqual(chosen('google')['generation']['model'],'gemini-3-pro-image')
    def test_google_speed(self):self.assertEqual(chosen('google',purpose='speed')['generation']['model'],'gemini-3.1-flash-image')
    def test_authorized_cross_provider(self):self.assertEqual(chosen('openai',['openai','anthropic'])['critic']['provider'],'anthropic')
    def test_claude_no_image(self):self.assertRaisesRegex(ValueError,'no authorized',chosen,'anthropic')
    def test_claude_connected_generator(self):self.assertEqual(chosen('anthropic',['anthropic','google'])['generation']['provider'],'google')
    def test_missing_native_model(self):
        inv=inventory();inv['models'][0]['available']=False;self.assertEqual(route(inv,'openai',['openai'])['generation']['model'],'gpt-image-2.6-flare')
    def test_no_unauthorized_fallback(self):
        inv=inventory();[r.update(available=False) for r in inv['models'] if r['provider']=='openai' and r['role']=='image_generation'];self.assertRaises(ValueError,route,inv,'openai',['openai'])
    def test_freshness(self):
        self.assertRaisesRegex(ValueError,'refresh',route,inventory(),'openai',['openai'],check_fresh=True,today=date(2026,12,20));self.assertEqual(route(inventory(),'openai',['openai'],check_fresh=True,today=date(2026,12,5))['status'],'ROUTED_HOST_EXECUTION_REQUIRED')
    def test_future_model_in_inventory(self):
        inv=inventory();[r.update(quality_rank=90) for r in inv['models'] if r['provider']=='openai' and r['role']=='image_generation'];inv['models'].append(entry('openai','future-fixture-model','image_generation','openai.images',100,100));self.assertEqual(route(inv,'openai',['openai'])['generation']['model'],'future-fixture-model')
    def test_policy_tamper(self):
        p=chosen();p['generation']['model']='changed';self.assertRaises(ValueError,validate_policy,p)
    def test_unknown_model_review_only(self):
        p=chosen();r=record(p);r['confirmed_model']='UNKNOWN';self.assertFalse(generation_record(p,r))
    def test_different_model_blocked(self):
        p=chosen();r=record(p);r['confirmed_model']='gpt-image-2.5-sunburst';self.assertRaises(ValueError,generation_record,p,r)
    def test_synthetic_marker(self):
        p=chosen();r=record(p);r['fixture_only']=True;self.assertFalse(generation_record(p,r))
    def test_opaque_native_host_stays_review_only(self):
        inv=inventory();inv['models'].append(entry('openai',HOST_AUTO,'image_generation','host.imagegen',100,100));p=route(inv,'openai',['openai'],purpose='speed');self.assertEqual(p['generation']['model'],HOST_AUTO);r=record(p);r['confirmed_model']='UNKNOWN';self.assertFalse(generation_record(p,r));r['confirmed_model']='gpt-image-2.6-sunburst';self.assertFalse(generation_record(p,r));r['confirmed_model']=HOST_AUTO;self.assertRaises(ValueError,generation_record,p,r)
    def test_unknown_not_selectable(self):
        inv=inventory();inv['models'][0]['model']='UNKNOWN';self.assertRaises(ValueError,route,inv,'openai',['openai'])
    def test_bad_official_domain(self):
        inv=inventory();inv['models'][0]['official_doc']='https://developers.openai.com.example.com/models';self.assertRaises(ValueError,route,inv,'openai',['openai'])
    def test_claude_native_generation_mislabel(self):
        inv=inventory();inv['models'].append(entry('anthropic','fixture','image_generation','anthropic.messages',100,50));self.assertRaises(ValueError,route,inv,'anthropic',['anthropic'])
class ProviderTests(unittest.TestCase):
    def setUp(self):
        self.t=tempfile.TemporaryDirectory();self.root=Path(self.t.name);self.img=self.root/'actual-render.png';Image.new('RGB',(768,512),'white').save(self.img);self.encoded=base64.b64encode(self.img.read_bytes()).decode();self.job={'job_id':'fixture','prompt':'Synthetic test image, no source data','external_api_consent':True};self.result={'decision':'ACCEPT','summary':'Synthetic structured response fixture only','defects':[]};self.screen={'artifacts':{'pptx':'a'*64,'pdf':'b'*64,'html':'c'*64},'visual':{'pages':[{'slide':1,'image':str(self.img),'sha256':sha(self.img)}]}};self.brief={'slides':[{'title':'원문 문구','evidence_ids':['A']}],'evidence':[{'id':'A','quote':'원문 문구'}]}
    def tearDown(self):self.t.cleanup()
    def send(self,p,role,m,payload,*,allow_external):
        self.assertTrue(allow_external);self.assertNotIn('api_key',payload);self.assertIn(p,('openai','google','anthropic'))
        if role=='image_generation':
            if p=='openai':return {'model':m,'data':[{'b64_json':self.encoded}]},'gen-fixture','a'*64
            self.assertEqual(payload['generationConfig']['imageConfig']['aspectRatio'],'16:9');return {'modelVersion':m,'candidates':[{'finishReason':'STOP','content':{'parts':[{'inlineData':{'mimeType':'image/png','data':self.encoded}}]}}]},'gen-fixture','a'*64
        s=json.dumps(self.result)
        if p=='openai':return {'model':m,'status':'completed','output':[{'type':'message','content':[{'type':'output_text','text':s}]}]},'vision-fixture','b'*64
        if p=='google':return {'modelVersion':m,'candidates':[{'finishReason':'STOP','content':{'parts':[{'text':s}]}}]},'vision-fixture','b'*64
        return {'model':m,'stop_reason':'end_turn','content':[{'type':'text','text':s}]},'vision-fixture','b'*64
    def test_openai_image_transport_fixture(self):
        p=chosen();r=generate(p,self.job,self.root/'out',True,self.send);self.assertTrue(generation_record(p,r));self.assertEqual(r['image_sha256'],sha(self.img))
    def test_google_image_transport_fixture(self):
        p=chosen('google');r=generate(p,self.job,self.root/'out',True,self.send);self.assertTrue(generation_record(p,r));self.assertEqual(r['image_sha256'],sha(self.img))
    def test_no_api_consent(self):self.assertRaises(ValueError,generate,chosen(),self.job,self.root/'out',False,lambda *a,**k:self.fail('API must not be called'))
    def test_unknown_openai_response(self):
        def send(*a,**k):return {'data':[{'b64_json':self.encoded}]},'gen','a'*64
        p=chosen();r=generate(p,self.job,self.root/'out',True,send);self.assertEqual(r['confirmed_model'],'UNKNOWN');self.assertFalse(generation_record(p,r))
    def test_other_model_no_written_output(self):
        def send(*a,**k):return {'model':'wrong-model','data':[{'b64_json':self.encoded}]},'gen','a'*64
        self.assertRaises(ValueError,generate,chosen(),self.job,self.root/'out',True,send);self.assertFalse((self.root/'out').exists())
    def review(self,p):
        o=vision_order(p,self.screen,self.brief);r=critique(p,o,1,True,self.send);return {'schema':'apex-vision-review-v1','model_policy_sha256':digest(p),'artifact_hashes':self.screen['artifacts'],'pages':[r]}
    def test_openai_vision_transport_fixture(self):
        p=chosen();self.assertEqual(verify_vision(p,self.screen,self.brief,self.review(p),['gen-fixture'])['status'],'VISION_RECORD_BOUND_ONLY')
    def test_google_vision_transport_fixture(self):
        p=chosen('google');self.assertEqual(verify_vision(p,self.screen,self.brief,self.review(p),['gen-fixture'])['status'],'VISION_RECORD_BOUND_ONLY')
    def test_claude_vision_transport_fixture(self):
        p=chosen('openai',['openai','anthropic']);self.assertEqual(verify_vision(p,self.screen,self.brief,self.review(p),['gen-fixture'])['status'],'VISION_RECORD_BOUND_ONLY')
    def test_vision_no_consent(self):
        p=chosen();o=vision_order(p,self.screen,self.brief);self.assertRaises(ValueError,critique,p,o,1,False,lambda *a,**k:self.fail('API must not be called'))
    def test_vision_defects_block(self):
        p=chosen();r=self.review(p);r['pages'][0]['result']={'decision':'REJECT','summary':'test','defects':[{'category':'CLIP','severity':'BLOCKER','description':'test','bbox':[0,0,.5,.5]}]};self.assertEqual(verify_vision(p,self.screen,self.brief,r,['gen-fixture'])['status'],'BLOCKED_VISION_DEFECTS')
    def test_vision_call_reuse(self):
        p=chosen();r=self.review(p);r['pages'][0]['provider_request_id']='gen-fixture';self.assertRaises(ValueError,verify_vision,p,self.screen,self.brief,r,['gen-fixture'])
    def test_vision_wrong_render(self):
        p=chosen();r=self.review(p);Image.new('RGB',(768,512),'blue').save(self.img);self.assertRaises(ValueError,verify_vision,p,self.screen,self.brief,r,['gen-fixture'])
    def test_vision_wrong_source(self):
        p=chosen();r=self.review(p);self.brief['evidence'][0]['quote']='new';self.assertRaises(ValueError,verify_vision,p,self.screen,self.brief,r,['gen-fixture'])
    def test_vision_fixture_rejected(self):
        p=chosen();r=self.review(p);r['pages'][0]['fixture_only']=True;self.assertRaises(ValueError,verify_vision,p,self.screen,self.brief,r,['gen-fixture'])
class PremiumIntegration(unittest.TestCase):
    def setUp(self):
        from test_premium_v55 import PremiumTests
        self.t=PremiumTests();self.t.setUp();self.img,self.rec=self.t.bind();self.b=self.t.b;self.root=self.t.root;self.p=chosen('google');self.b['model_routing']=self.p;self.r=load(self.rec);self.r.update(record(self.p));self.update()
    def tearDown(self):self.t.tearDown()
    def update(self):save(self.rec,self.r);self.b['assets']['hero']['generation_record_sha256']=sha(self.rec)
    def test_routed_premium_record(self):
        from premium_v55 import preflight
        p=preflight(self.b,self.root);self.assertEqual(p['status'],'INTERNAL_BUILD_ALLOWED');self.assertFalse(p['model_unverified_slides']);self.assertEqual(p['assets'][0]['confirmed_model'],'gemini-3-pro-image')
    def test_routed_missing_art_order(self):
        from premium_v55 import prepare
        self.b['assets']={};bp=self.root/'brief.json';save(bp,self.b);r=prepare(bp,self.root/'prepare.json');self.assertEqual(r['host_image_orders'][0]['requested_model'],'gemini-3-pro-image');self.assertEqual(r['host_image_orders'][0]['model_policy_sha256'],digest(self.p))
    def test_routed_unknown_review_only(self):
        from premium_v55 import preflight
        self.r['confirmed_model']='UNKNOWN';self.update();self.assertEqual(preflight(self.b,self.root)['model_unverified_slides'],[1])
    def test_routed_g7_binding(self):
        g={'model_routing':self.p,'assets':[{**record(self.p),'verified_model':self.r['confirmed_model'],'model_evidence':'fixture','slides':[1],'derived':{'sha256':sha(self.img)}}]};self.assertEqual(len(bind_g7(self.b,self.root,g)),1);g['assets'][0]['derived']['sha256']='0'*64;self.assertRaises(ValueError,bind_g7,self.b,self.root,g)
    def test_routed_g7_actual_pptx_html(self):
        from test_image_gate_v42 import TestImageGate
        from image_gate_v42 import evaluate
        t=TestImageGate();t.setUp()
        try:
            t.m['model_routing']=self.p
            for i,a in enumerate(t.m['assets']):a.update(**record(self.p));a.update(verified_model=self.p['generation']['model'],model_evidence='synthetic fixture',generation_id=f'fixture-{i}')
            self.assertEqual(evaluate(t.m,t.root)['status'],'RELEASE_ELIGIBLE');t.m['assets'][0]['verified_model']='UNKNOWN';self.assertEqual(evaluate(t.m,t.root)['status'],'BLOCKED')
        finally:t.tearDown()
    def test_new_register(self):
        from apex64_acceptance import REQUIRED_RC11,validate
        CURRENT_VERSION,CURRENT_SCHEMA="6.0.0-rc.11","apex-v6-acceptance-register-v7"
        rows=[dict(id=x,state='PARTIAL',scope='s',requirement='r',acceptance='a',remaining='r',observed='o',evidence=[]) for x in sorted(REQUIRED_RC11)];r=dict(schema=CURRENT_SCHEMA,version=CURRENT_VERSION,items=rows);self.assertFalse(validate(r,Path('.'),CURRENT_VERSION)['errors']);r['items'].pop();self.assertTrue(validate(r,Path('.'),CURRENT_VERSION)['errors'])
if __name__=='__main__':unittest.main()

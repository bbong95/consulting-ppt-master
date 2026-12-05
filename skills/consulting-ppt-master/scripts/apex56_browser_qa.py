"""Actual direct-file or explicitly content-only Chromium screen checks.
Check every page at desktop and mobile sizes, bind file hash and URI, reject
requests for any secondary resources. No physical network or Office attestation.
"""
from pathlib import Path
from apex56_integrity import sha, norm, DOTS, save, load
from apex_platform import find_chromium
from apex69_browser_controls import missing_objects, geometry, reachable, keyboard_motion


def allowed_request(url,resource_type,uri,content_only):
 return url.startswith(('data:','blob:','about:')) or (not content_only and resource_type=='document' and url==uri)


def inspect(path,expected,require_chrome=True,content_only=False,chromium=None):
 from playwright.sync_api import sync_playwright
 errors=[];external=[];js=[];snap=[];mobile=[];tests={};motion_report={};p=Path(path).resolve();before=sha(p);uri=p.as_uri()
 if not isinstance(expected,list) or not expected or any(not isinstance(x,list) or any(not isinstance(t,str) or not t.strip() for t in x) for x in expected):raise ValueError('explicit per-page nonempty authored text inventory required')
 if chromium is not None and not Path(chromium).is_file():raise ValueError('explicit Chromium executable not found')
 def record(req):
  if not allowed_request(req.url,req.resource_type,uri,content_only):external.append(req.url)
 with sync_playwright() as pw:
  browser=pw.chromium.launch(executable_path=find_chromium(chromium),args=['--no-sandbox'])
  ctx=browser.new_context(offline=True,viewport={'width':1280,'height':850},reduced_motion='reduce');page=ctx.new_page();page.on('request',record);page.on('pageerror',lambda e:js.append(str(e)))
  def page_screen(i,exp):
   opt=page.locator('#jump option').nth(i).get_attribute('value');page.select_option('#jump',opt);page.wait_for_timeout(25);text=page.locator('#view').text_content();objects=page.locator('#view .textnode, #view text').all_text_contents();missing=missing_objects(exp,objects);overflow=page.locator('#view .textnode').evaluate_all('(xs)=>xs.filter(x=>x.scrollHeight>x.clientHeight+2||x.scrollWidth>x.clientWidth+2).length');dots=any(c in text for c in DOTS)
   return {'slide':i+1,'missing':missing,'overflow':overflow,'prohibited_separator':dots,'text_objects':len(objects),'geometry':geometry(page),'controls_unreachable':[x['id'] for x in reachable(page) if not x['reachable']]}
  def assess(rows,scope):
   if len(rows)!=len(expected):errors.append(scope+': incomplete page coverage')
   for r in rows:
    if r['missing']:errors.append(f'{scope}/S{r["slide"]}: HTML text missing {r["missing"]}')
    if r['overflow']:errors.append(f'{scope}/S{r["slide"]}: HTML text overflow {r["overflow"]}')
    if r['prohibited_separator']:errors.append(f'{scope}/S{r["slide"]}: HTML middle dot')
    if not all(r['geometry'].values()):errors.append(f'{scope}/S{r["slide"]}: viewport geometry {r["geometry"]}')
    if r['controls_unreachable']:errors.append(f'{scope}/S{r["slide"]}: unreachable controls {r["controls_unreachable"]}')
  try:
   if content_only:
    page.set_content(p.read_text(encoding='utf-8'),wait_until='load',timeout=20000);tests['content_load']=True
   else:
    page.goto(uri,wait_until='load',timeout=20000);tests['file_direct_open']=page.url==uri
    if not tests['file_direct_open']:raise ValueError('not the exact file URI')
   page.wait_for_selector('#view',timeout=5000);page.evaluate('document.fonts.ready');options=page.locator('#jump option').count();tests['page_count']=options==len(expected)
   if options!=len(expected):errors.append('slide count mismatch')
   for i,exp in enumerate(expected[:options]):snap.append(page_screen(i,exp))
   assess(snap,'desktop')
   if require_chrome:
    page.locator('#a56-open').click();tests['search_open']=page.locator('#a56-dialog').evaluate('(d)=>d.open');page.locator('#a56-search').fill('zz-no-matches-zz');tests['empty_state']=page.locator('#a56-empty').is_visible();page.keyboard.press('Escape');tests['escape_close']=not page.locator('#a56-dialog').evaluate('(d)=>d.open');page.locator('#a56-theme').click();tests['theme_toggle']=page.locator('html').get_attribute('data-apex56-theme')=='light'
   # Test each page, not only the last desktop page, in portrait and landscape.
   for width,height in ((390,844),(844,390)):
    page.set_viewport_size({'width':width,'height':height});page.wait_for_timeout(50);rows=[]
    for i,exp in enumerate(expected[:options]):
     row=page_screen(i,exp);row['document_overflow']=not page.evaluate('document.documentElement.scrollWidth <= innerWidth+1');rows.append(row)
    assess(rows,f'{width}x{height}');tests[f'viewport_{width}x{height}']=len(rows)==len(expected) and all(not r['document_overflow'] for r in rows);mobile.append({'viewport':[width,height],'pages':rows})
   page.set_viewport_size({'width':1280,'height':850});page.wait_for_timeout(50);motion_report=keyboard_motion(page);tests.update({'motion_'+k:v for k,v in motion_report['checks'].items()});tests['mobile_no_document_overflow']=all(tests.get(f'viewport_{w}x{h}',False) for w,h in ((390,844),(844,390)));page.locator('#prev').focus();tests['keyboard_focus']=page.evaluate("()=>document.activeElement.id==='prev'")
   if not all(tests.values()):errors.append('browser check failed: '+str({k:v for k,v in tests.items() if not v}))
  except Exception as e:errors.append(str(e))
  finally:ctx.close();browser.close()
 if external:errors.append('secondary resource requests attempted')
 if js:errors.append('JavaScript errors')
 if sha(p)!=before:errors.append('HTML changed during browser verification')
 return {'status':'BLOCKED' if errors else 'CONTENT_LOAD_SCREEN_ONLY' if content_only else 'BROWSER_SCREEN_PASS_ONLY','errors':errors,'checks':tests,'motion_report':motion_report,'pages':snap,'mobile_pages':mobile,'external_requests':external,'js_errors':js,'html_sha256':before,'release_eligible':False,'limits':'Content loading only; file:// not verified.' if content_only else 'Actual exact Chromium file:// test, not physical isolation, Windows Office or all accessibility/motion semantics.'}

if __name__=='__main__':
 import argparse,json
 a=argparse.ArgumentParser(description=__doc__);a.add_argument('html');a.add_argument('--expected',required=True,help='JSON array of per-page authored text arrays from trusted Scene');a.add_argument('--sha256',required=True,help='expected final HTML hash');a.add_argument('--out',required=True);a.add_argument('--chromium');a.add_argument('--content-only',action='store_true');x=a.parse_args();p=Path(x.html);o=Path(x.out)
 if o.exists():raise SystemExit('output report must be new')
 if sha(p)!=x.sha256:raise SystemExit('input HTML hash mismatch')
 try:r=inspect(p,load(x.expected),content_only=x.content_only,chromium=x.chromium)
 except Exception as e:r={'status':'BLOCKED','errors':[str(e)],'release_eligible':False}
 if sha(p)!=x.sha256:r['status']='BLOCKED';r['errors'].append('input changed')
 save(o,r);print(json.dumps(r,ensure_ascii=False));raise SystemExit(0 if r['status']=='BROWSER_SCREEN_PASS_ONLY' else 2)

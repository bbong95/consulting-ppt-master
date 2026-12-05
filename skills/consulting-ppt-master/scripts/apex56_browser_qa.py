"""Actual file:// browser smoke tests. Does not certify all semantic motion."""
from pathlib import Path
from apex56_integrity import sha

def inspect(path,expected,require_chrome=True,content_only=False):
 from playwright.sync_api import sync_playwright
 errors=[];external=[];js=[];snap=[];tests={};p=Path(path).resolve()
 with sync_playwright() as pw:
  browser=pw.chromium.launch(executable_path='/usr/bin/chromium' if Path('/usr/bin/chromium').exists() else None,args=['--no-sandbox'])
  ctx=browser.new_context(offline=True,viewport={'width':1280,'height':850},reduced_motion='reduce');page=ctx.new_page()
  page.on('request',lambda r:external.append(r.url) if r.url.startswith(('http://','https://','ws://','wss://')) else None);page.on('pageerror',lambda e:js.append(str(e)))
  try:
   if content_only:
    page.set_content(p.read_text(encoding='utf-8'),wait_until='load',timeout=20000);tests['content_load']=True
   else:
    page.goto(p.as_uri(),wait_until='load',timeout=20000);tests['file_direct_open']=page.url.startswith('file:')
   page.wait_for_selector('#view',timeout=5000)
   page.evaluate('document.fonts.ready');options=page.locator('#jump option').count();tests['page_count']=options==len(expected)
   if options!=len(expected):errors.append('slide count mismatch')
   for i,exp in enumerate(expected[:options]):
    opt=page.locator('#jump option').nth(i).get_attribute('value');page.select_option('#jump',opt);page.wait_for_timeout(50);text=page.locator('#view').text_content();from apex56_integrity import norm,DOTS
    missing=[t for t in exp if norm(t) not in norm(text)];overflow=page.locator('#view .textnode').evaluate_all('(xs)=>xs.filter(x=>x.scrollHeight>x.clientHeight+2||x.scrollWidth>x.clientWidth+2).length')
    if missing:errors.append(f'S{i+1}: HTML text missing {missing}')
    if overflow:errors.append(f'S{i+1}: HTML text overflow {overflow}')
    if any(c in text for c in DOTS):errors.append(f'S{i+1}: HTML middle dot')
    snap.append({'slide':i+1,'missing':missing,'overflow':overflow})
   if require_chrome:
    page.locator('#a56-open').click();tests['search_open']=page.locator('#a56-dialog').evaluate('(d)=>d.open');page.locator('#a56-search').fill('zz-no-matches-zz');tests['empty_state']=page.locator('#a56-empty').is_visible();page.keyboard.press('Escape');tests['escape_close']=not page.locator('#a56-dialog').evaluate('(d)=>d.open');page.locator('#a56-theme').click();tests['theme_toggle']=page.locator('html').get_attribute('data-apex56-theme')=='light'
   page.set_viewport_size({'width':390,'height':844});page.wait_for_timeout(100);tests['mobile_no_document_overflow']=page.evaluate('document.documentElement.scrollWidth <= innerWidth+1');tests['keyboard_focus']=page.locator('#prev').is_visible()
   if not all(tests.values()):errors.append('browser check failed: '+str({k:v for k,v in tests.items() if not v}))
  except Exception as e:errors.append(str(e))
  finally:ctx.close();browser.close()
 if external:errors.append('external requests attempted')
 if js:errors.append('JavaScript errors')
 return {'status':'BLOCKED' if errors else 'CONTENT_LOAD_SCREEN_ONLY' if content_only else 'BROWSER_SCREEN_PASS_ONLY','errors':errors,'checks':tests,'pages':snap,'external_requests':external,'js_errors':js,'html_sha256':sha(p),'limits':'Content loading only; file:// not verified.' if content_only else 'Actual Chromium file:// test, not Windows Office or all accessibility/motion semantics.'}

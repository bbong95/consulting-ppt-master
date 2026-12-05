"""Actual offline browser smoke + interaction tests for the seven-scene demo."""
import argparse,json
from pathlib import Path
from playwright.sync_api import sync_playwright
from apex_platform import find_chromium
p=argparse.ArgumentParser();p.add_argument('html',type=Path);p.add_argument('--out',type=Path,required=True);p.add_argument('--chromium',default=find_chromium());a=p.parse_args();a.out.mkdir(parents=True,exist_ok=True)
errors=[];external=[];results={}
with sync_playwright() as sp:
 b=sp.chromium.launch(executable_path=a.chromium,headless=True,args=['--no-sandbox','--disable-gpu']);ctx=b.new_context(viewport={'width':1600,'height':1000},offline=True);page=ctx.new_page();page.on('pageerror',lambda e:errors.append(str(e)));page.on('request',lambda r:external.append(r.url) if not r.url.startswith(('file:','data:','blob:')) else None);page.set_content(a.html.read_text(encoding='utf8'),wait_until='load');page.wait_for_timeout(1700);results['d3_version']=page.evaluate('window.apexDiagnostics.d3');results['file_url']='blocked by host browser policy; tested via offline set_content';results['slides']=page.locator('.scene').count();assert results['slides']==7
 for i in range(1,8):
  if i>1:page.locator('#next').click();page.wait_for_timeout(1500)
  assert page.locator('.scene:visible').count()==1
  page.screenshot(path=str(a.out/f'html-{i}.png'))
  if i==2:
   assert page.locator('.scene:visible .d3-line').count()==2
   rect=page.locator('.scene:visible .d3-live rect').bounding_box();page.mouse.move(rect['x']+rect['width']*.7,rect['y']+rect['height']*.5);page.wait_for_timeout(100);results['trend_tooltip']=page.locator('#tip').inner_text();assert '월' in results['trend_tooltip']
  if i==3:assert page.locator('.scene:visible .d3-live circle').count()==4;results['comparison_marks']=4
  if i==4:assert page.locator('.scene:visible .d3-live path').count()==3;results['composition_marks']=3
  if i==5:assert page.locator('.scene:visible [class^="flow-"]').count()==6;results['flow_links']=6
  if i==6:
   btn=page.locator('.scene:visible .orbit');btn.click();page.wait_for_timeout(500);assert page.evaluate('window.apexDiagnostics.activeLayer')==0;assert float(page.locator('.scene:visible .layer-1').first.evaluate('(e)=>getComputedStyle(e).opacity'))<.3;page.screenshot(path=str(a.out/'layer-focus.png'));btn.focus();page.keyboard.press('Enter');page.wait_for_timeout(500);assert page.evaluate('window.apexDiagnostics.activeLayer')==1;results['layer_focus']=True
 page.locator('#motion').click();assert page.locator('#motion').inner_text()=='MOTION OFF';page.keyboard.press('Home');assert page.locator('.scene:visible').get_attribute('data-key')=='cover';results['keyboard_navigation']=True;results['motion_toggle']=True
 for width,height in [(1366,768),(390,844)]:
  page.set_viewport_size({'width':width,'height':height});page.wait_for_timeout(150);assert page.evaluate('document.documentElement.scrollWidth <= innerWidth');page.screenshot(path=str(a.out/f'viewport-{width}.png'))
 results['viewports_checked']=[[1600,1000],[1366,768],[390,844]];ctx.close();ctx=b.new_context(reduced_motion='reduce',offline=True,viewport={'width':1280,'height':720});q=ctx.new_page();q.set_content(a.html.read_text(encoding='utf8'),wait_until='load');assert q.locator('#motion').inner_text()=='MOTION OFF';results['reduced_motion']=True;b.close()
results['page_errors']=errors;results['external_requests']=external;assert not errors and not external;print(json.dumps(results,ensure_ascii=False,indent=2));(a.out/'browser.json').write_text(json.dumps(results,ensure_ascii=False,indent=2),encoding='utf8')

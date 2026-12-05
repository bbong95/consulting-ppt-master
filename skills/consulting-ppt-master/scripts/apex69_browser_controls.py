"""Actual browser checks for displayed text objects, reachable controls and playback.
All checks are scoped to the current HTML runtime, not physical network isolation.
"""
from collections import Counter
from apex56_integrity import norm

def missing_objects(expected,observed):
    missing=Counter(norm(t) for t in expected)-Counter(norm(t) for t in observed)
    return list(missing.elements())

def geometry(page):
    return page.evaluate('''()=>{const nav=document.querySelector('nav'), view=document.querySelector('#view'); const a=nav.getBoundingClientRect(),b=view.getBoundingClientRect(); const inside=r=>r.width>0&&r.height>0&&r.left>=-1&&r.top>=-1&&r.right<=innerWidth+1&&r.bottom<=innerHeight+1; return {nav:inside(a),canvas:inside(b),separated:b.bottom<=a.top+1}}''')

def reachable(page):
    """Scroll each non-hidden enabled control to a reachable viewport position.
    hit testing catches clipped and overlaid controls, not just scrollWidth.
    """
    return page.evaluate('''()=>{const nav=document.querySelector('nav'),old=nav.scrollTop,oldx=nav.scrollLeft,rows=[];for(const e of nav.querySelectorAll('button,select,input')){if(e.disabled||!e.getClientRects().length||getComputedStyle(e).visibility==='hidden')continue;e.scrollIntoView({block:'nearest',inline:'nearest'});const r=e.getBoundingClientRect(),n=nav.getBoundingClientRect(),x=r.left+r.width/2,y=r.top+r.height/2;const hit=document.elementFromPoint(x,y);rows.push({id:e.id,reachable:r.width>0&&r.height>0&&r.left>=Math.max(0,n.left)-1&&r.right<=Math.min(innerWidth,n.right)+1&&r.top>=Math.max(0,n.top)-1&&r.bottom<=Math.min(innerHeight,n.bottom)+1&&!!hit&&(hit===e||e.contains(hit))});}nav.scrollTop=old;nav.scrollLeft=oldx;return rows}''')

def keyboard_motion(page):
    """Actual WAAPI playback controls for the reference and premium runtimes.
    Unknown older shells are not claimed to pass animation checks.
    """
    ref=page.locator('#seek').count()>0;premium=page.locator('#motion-seek').count()>0
    if not ref and not premium:return {'scope':'legacy_shell_no_playback_test','checks':{}}
    seek='#seek' if ref else '#motion-seek';pause='#pause' if ref else '#pause-motion';checks={}
    def states():return page.evaluate("()=>document.querySelector('#view').getAnimations({subtree:true}).map(a=>({state:a.playState,t:a.currentTime,end:a.effect.getComputedTiming().endTime}))")
    page.select_option('#jump',index=0)
    checks['reduced_motion_no_animations']=not states()
    page.locator('#motion').click();checks['reduced_motion_toggle_respected']=not states()
    page.emulate_media(reduced_motion='no-preference')
    if 'OFF' in page.locator('#motion').inner_text():page.locator('#motion').click()
    checks['actual_animation_created']=bool(states())
    page.locator(seek).evaluate("e=>{e.value=50;e.dispatchEvent(new Event('input',{bubbles:true}))}")
    page.wait_for_timeout(70);s=states();checks['seek_paused_at_half']=bool(s) and all(a['state']=='paused' and a['t'] is not None and abs(a['t']-max(x['end'] for x in s)/2)<5 for a in s)
    page.locator(pause).click();checks['resume_runs']=any(a['state']=='running' for a in states())
    page.locator('#replay').click();checks['replay_created']=bool(states())
    page.emulate_media(reduced_motion='reduce');page.wait_for_timeout(100);checks['reduced_motion_change_cancels']=not states()
    # Test actual keyboard navigation on the page, not simply visibility of a button.
    page.locator('#prev').focus();checks['keyboard_focus']=page.evaluate("()=>document.activeElement.id==='prev'")
    if page.locator('#jump option').count()>1:
        page.locator('#next').focus();page.keyboard.press('Enter');checks['keyboard_next']=page.locator('#jump').input_value()=='1'
        page.locator('#prev').focus();page.keyboard.press('Enter');checks['keyboard_prev']=page.locator('#jump').input_value()=='0'
    return {'scope':'reference' if ref else 'premium','checks':checks}

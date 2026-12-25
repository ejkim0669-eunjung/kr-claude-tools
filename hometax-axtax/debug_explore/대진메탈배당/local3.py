# SWTA0112 기간 고르기 연습(조회 안 누름): 귀속 12 → 지급 칸이 어떻게 따라오나
import sys,os,json
sys.path.insert(0,r'C:\hometax-axtax')
from wehago_interest_wht_axtax import *
D=os.path.dirname(os.path.abspath(__file__))
PJ="""()=>[...document.querySelectorAll('div,span,input')].filter(e=>{const b=e.getBoundingClientRect();return b.top>170&&b.top<205&&b.left>150&&b.left<670&&(e.tagName=='INPUT'||e.children.length==0||e.tabIndex==0)}).map(e=>{const b=e.getBoundingClientRect();return [e.tagName,e.className,e.id,(e.value||e.innerText||'').trim(),Math.round(b.left),Math.round(b.top),Math.round(b.width),Math.round(b.height),e.tabIndex]})"""
with sync_playwright() as p:
    c=p.chromium.connect_over_cdp(CDP).contexts[0]; sa=open_firm(c,'대진메탈')
    try:
        go(sa,'SWTA0112',first=True)
        for r in ev(sa,PJ): print(r)
        sa.mouse.click(275,189); sa.wait_for_timeout(1200); sa.screenshot(path=os.path.join(D,'l3a.png'))
        its=[(a.inner_text(),a.bounding_box()) for a in sa.locator('a:visible,li:visible').all() if re.fullmatch(r'\d{2}',a.inner_text().strip())]; print(its)
        hit=[a for a in sa.locator('a:visible').all() if a.inner_text().strip()=='12']
        if len(hit)==1: hit[0].click()
        sa.wait_for_timeout(1200); sa.screenshot(path=os.path.join(D,'l3b.png')); print('---',dlg(sa))
        for r in ev(sa,PJ): print(r)
    finally: sa.close()

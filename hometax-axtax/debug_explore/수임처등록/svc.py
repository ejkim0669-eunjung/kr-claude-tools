"""서비스 제공형태 목록에서 '0.기장' 고르기 — 열린 목록 안 요소를 글자로 찾아 그 중심 클릭."""
import sys, time; sys.path.insert(0, r"C:\hometax-axtax")
from axtax_common import CDP, wehago_main
from playwright.sync_api import sync_playwright
with sync_playwright() as p:
    m = wehago_main(p.chromium.connect_over_cdp(CDP).contexts[0])
    if not m.evaluate("()=>[...document.querySelectorAll('li,div,span,a')].some(e=>e.offsetParent&&e.innerText.trim()==='1.신고대리')"):
        m.locator("#serviceType").click(); time.sleep(0.6)
    r = m.evaluate("""()=>{const c=[...document.querySelectorAll('li,div,span,a')].filter(e=>e.offsetParent&&e.id!=='serviceType'&&e.innerText.trim()==='0.기장');
        const e=c[c.length-1]; if(!e) return null; const b=e.getBoundingClientRect(); return {n:c.length,x:b.x+b.width/2,y:b.y+b.height/2,tag:e.tagName}}""")
    print(r)
    m.mouse.click(r["x"], r["y"]); time.sleep(0.8)
    print("서비스:", m.locator("#serviceType").inner_text())

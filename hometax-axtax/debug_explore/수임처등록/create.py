"""'수임처 생성' 한 번 누르고 뜬 창 글자·캡처만. 뒤따르는 확인창은 누르지 않음."""
import sys, time; sys.path.insert(0, r"C:\hometax-axtax")
from axtax_common import CDP, wehago_main
from playwright.sync_api import sync_playwright
with sync_playwright() as p:
    m = wehago_main(p.chromium.connect_over_cdp(CDP).contexts[0])
    b = m.locator("button:has-text('수임처 생성') >> visible=true"); assert b.count() == 1, b.count()
    b.first.click(); time.sleep(3)
    al = m.evaluate("()=>[...document.querySelectorAll('.dialog_wrap,.WSC_LUXAlert,.WSC_LUXConfirm,[role=dialog]')].filter(e=>e.offsetParent||getComputedStyle(e).display!=='none').map(e=>e.innerText.trim().slice(0,200)).filter(Boolean)")
    print("뜬 창:", al)
    print("신규생성 창 남음:", m.locator("text=수임처 신규생성 >> visible=true").count())
    m.screenshot(path=r"debug_explore\수임처등록\after.png")

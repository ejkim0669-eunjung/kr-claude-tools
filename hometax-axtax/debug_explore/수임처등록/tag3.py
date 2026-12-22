"""선앤선 줄 '태그추가' 눌러 뜬 창 캡처·글자(아직 저장 안 함)."""
import sys, time; sys.path.insert(0, r"C:\hometax-axtax")
from axtax_common import CDP, wehago_main
from playwright.sync_api import sync_playwright
with sync_playwright() as p:
    m = wehago_main(p.chromium.connect_over_cdp(CDP).contexts[0])
    row = m.locator("li:has-text('611-88-03751') >> visible=true"); assert row.count() == 1, row.count()
    row.first.locator("text=선앤선 주식회사").hover(); time.sleep(0.8)
    row.first.locator("button:has-text('태그추가')").click(); time.sleep(1.5)
    m.screenshot(path=r"debug_explore\수임처등록\tag3.png")
    print(m.evaluate("()=>[...document.querySelectorAll('input,button')].filter(e=>e.offsetParent).map(e=>e.tagName+':'+(e.placeholder||e.innerText||'').trim().slice(0,25)).filter(s=>/태그|저장|확인|추가|등록|취소/.test(s))"))

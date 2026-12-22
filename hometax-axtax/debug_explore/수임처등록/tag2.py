"""읽기만: 선앤선 상호에 마우스 올려 뜨는 메뉴 캡처."""
import sys, time; sys.path.insert(0, r"C:\hometax-axtax")
from axtax_common import CDP, wehago_main
from playwright.sync_api import sync_playwright
with sync_playwright() as p:
    m = wehago_main(p.chromium.connect_over_cdp(CDP).contexts[0])
    n = m.locator("text=선앤선 주식회사 >> visible=true").last
    n.hover(); time.sleep(1.5)
    m.screenshot(path=r"debug_explore\수임처등록\tag2.png")
    print(m.evaluate("()=>[...document.querySelectorAll('button,a,li')].filter(e=>e.offsetParent&&/태그/.test(e.innerText)).map(e=>e.tagName+':'+e.innerText.trim().slice(0,30))"))

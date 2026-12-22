"""결과 1건 고르기 → 나머지 '2층' → 서비스 제공형태 0.기장 되돌리기 → 캡처. 생성 누르지 않음."""
import sys, time; sys.path.insert(0, r"C:\hometax-axtax")
from axtax_common import CDP, wehago_main
from playwright.sync_api import sync_playwright
with sync_playwright() as p:
    m = wehago_main(p.chromium.connect_over_cdp(CDP).contexts[0])
    f = [f for f in m.frames if "postcode" in f.url][0]
    hits = f.locator("text=경기 화성시 만세구 우정읍 기아자동차로 701 >> visible=true")
    assert hits.count() == 1, hits.count()
    hits.first.click(); time.sleep(2)
    rest = m.locator("input[placeholder^='나머지 주소'] >> visible=true").first
    rest.click(); rest.fill("2층"); time.sleep(0.4)
    m.locator("#serviceType").click(); time.sleep(0.6)
    opt = m.locator("text='0.기장' >> visible=true")
    print("0.기장 후보", opt.count(), [opt.nth(i).evaluate("e=>e.id||e.tagName") for i in range(opt.count())])
    for i in range(opt.count()):
        if opt.nth(i).evaluate("e=>e.id") != "serviceType": opt.nth(i).click(); break
    time.sleep(0.6)
    print("서비스:", m.locator("#serviceType").inner_text())
    m.screenshot(path=r"debug_explore\수임처등록\addr3.png")

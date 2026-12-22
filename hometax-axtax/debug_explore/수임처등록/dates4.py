"""회계기간 끝 = 2026.12.31 — 생성 누르지 않음."""
import sys, time; sys.path.insert(0, r"C:\hometax-axtax")
from axtax_common import CDP, wehago_main
from playwright.sync_api import sync_playwright
with sync_playwright() as p:
    m = wehago_main(p.chromium.connect_over_cdp(CDP).contexts[0])
    pick = m.locator("tr:has(th:has-text('기수 회계기간'))").first.locator(".WSC_LUXDatePicker")
    seg = pick.nth(1).locator("span[tabindex='0']")
    for i, v in ((0, "2026"), (1, "12"), (2, "31")):
        seg.nth(i).click(); time.sleep(0.2); m.keyboard.type(v, delay=80); time.sleep(0.4)
    m.locator("tr:has(th:has-text('인사연도'))").first.locator("th").click(); time.sleep(0.8)
    txt = lambda k: ".".join(pick.nth(k).locator("span[tabindex='0']").all_inner_texts())
    print("시작", txt(0), "끝", txt(1), "기수", m.locator("#entCnt").input_value())
    alerts = m.evaluate("()=>[...document.querySelectorAll('.WSC_LUXAlert')].filter(e=>getComputedStyle(e).display!=='none').map(e=>e.innerText.trim())")
    print("떠 있는 알림:", alerts)
    m.screenshot(path=r"debug_explore\수임처등록\ready.png")

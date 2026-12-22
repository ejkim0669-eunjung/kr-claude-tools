"""날짜 칸(가짜 입력 div, 숫자 8자리 타자) 채우기 + 기수 1 — 생성 누르지 않음."""
import sys, time; sys.path.insert(0, r"C:\hometax-axtax")
from axtax_common import CDP, wehago_main
from playwright.sync_api import sync_playwright
def put(m, box, digits):
    box.locator(".fakeinput").click(); time.sleep(0.3)
    m.keyboard.press("Control+a"); m.keyboard.press("Backspace"); m.keyboard.type(digits, delay=60); m.keyboard.press("Tab"); time.sleep(0.6)
    return box.locator(".fakeinput").inner_text()
with sync_playwright() as p:
    m = wehago_main(p.chromium.connect_over_cdp(CDP).contexts[0])
    print("개업:", put(m, m.locator("#openDate"), "20261204"))
    fy = m.locator("tr:has(th:has-text('기수 회계기간')) .fake_inputbox")
    print("회계기간 칸", fy.count(), [fy.nth(i).get_attribute("id") for i in range(fy.count())])
    print("시작:", put(m, fy.nth(0), "20261204"), "끝:", fy.nth(1).locator(".fakeinput").inner_text())
    k = m.locator("tr:has(th:has-text('기수 회계기간')) input >> visible=true").first
    k.click(); k.fill("1"); k.press("Tab"); time.sleep(0.5)
    print("기수:", k.input_value())
    m.locator("text=수임처 신규생성 >> visible=true").first.scroll_into_view_if_needed()
    m.screenshot(path=r"debug_explore\수임처등록\ready.png")

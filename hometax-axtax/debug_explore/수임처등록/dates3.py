"""회계기간 시작 = 2026.12.04 (월·일 조각 칸에 타자), 기수 확인 — 생성 누르지 않음."""
import sys, time; sys.path.insert(0, r"C:\hometax-axtax")
from axtax_common import CDP, wehago_main
from playwright.sync_api import sync_playwright
with sync_playwright() as p:
    m = wehago_main(p.chromium.connect_over_cdp(CDP).contexts[0])
    row = m.locator("tr:has(th:has-text('기수 회계기간'))").first
    pick = row.locator(".WSC_LUXDatePicker")
    seg = pick.nth(0).locator("span[tabindex='0']")
    for i, v in ((1, "12"), (2, "04")):
        seg.nth(i).click(); time.sleep(0.2); m.keyboard.type(v, delay=80); time.sleep(0.4)
    m.locator("tr:has(th:has-text('인사연도'))").first.locator("th").click(); time.sleep(0.6)
    txt = lambda k: ".".join(pick.nth(k).locator("span[tabindex='0']").all_inner_texts())
    print("시작", txt(0), "끝", txt(1), "기수", m.locator("#entCnt").input_value(), "개업", m.locator("#openDate .fakeinput").inner_text())
    m.screenshot(path=r"debug_explore\수임처등록\ready.png")

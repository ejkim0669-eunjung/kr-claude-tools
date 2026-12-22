"""끝날 = 2026.12.31: 조각마다 타자 직후 값 확인, 안 되면 달력 버튼 열어 캡처."""
import sys, time; sys.path.insert(0, r"C:\hometax-axtax")
from axtax_common import CDP, wehago_main
from playwright.sync_api import sync_playwright
with sync_playwright() as p:
    m = wehago_main(p.chromium.connect_over_cdp(CDP).contexts[0])
    pick = m.locator("tr:has(th:has-text('기수 회계기간'))").first.locator(".WSC_LUXDatePicker").nth(1)
    seg = pick.locator("span[tabindex='0']")
    for i, v in ():
        seg.nth(i).click(); time.sleep(0.3)
        for ch in v: m.keyboard.press(ch); time.sleep(0.15)
        time.sleep(0.4); print(i, v, "→", seg.all_inner_texts())
    if seg.all_inner_texts() != ["2026", "12", "31"]:
        pick.locator("button[tabindex='-1']").click(); time.sleep(1)
        m.screenshot(path=r"debug_explore\수임처등록\cal.png"); print("달력 열어 캡처")

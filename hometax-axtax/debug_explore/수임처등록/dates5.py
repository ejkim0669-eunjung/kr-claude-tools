"""끝날 조각 칸 반응 조사: 클릭 뒤 포커스 위치, 타자 직후 값."""
import sys, time; sys.path.insert(0, r"C:\hometax-axtax")
from axtax_common import CDP, wehago_main
from playwright.sync_api import sync_playwright
with sync_playwright() as p:
    m = wehago_main(p.chromium.connect_over_cdp(CDP).contexts[0])
    pick = m.locator("tr:has(th:has-text('기수 회계기간'))").first.locator(".WSC_LUXDatePicker").nth(1)
    seg = pick.locator("span[tabindex='0']")
    seg.nth(0).click(); time.sleep(0.3)
    print("포커스:", m.evaluate("()=>{const e=document.activeElement;return e.tagName+'|'+e.innerText.slice(0,10)+'|'+e.className}"))
    m.keyboard.press("ArrowDown"); time.sleep(0.4)
    print("ArrowDown 뒤:", pick.locator("span[tabindex='0']").all_inner_texts())

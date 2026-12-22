"""오른쪽(끝) 2026.12 의 31 → 선택 기간 확인 → 달력 '확인' → 칸 값 읽기. 수임처 생성 누르지 않음."""
import sys, time; sys.path.insert(0, r"C:\hometax-axtax")
from axtax_common import CDP, wehago_main
from playwright.sync_api import sync_playwright
K = 1.127
with sync_playwright() as p:
    m = wehago_main(p.chromium.connect_over_cdp(CDP).contexts[0])
    x, y = 1140 / K, 640 / K
    print("31 자리:", m.evaluate("([x,y])=>document.elementFromPoint(x,y).innerText", [x, y]))
    m.mouse.click(x, y); time.sleep(0.7)
    sel = m.evaluate("()=>[...document.querySelectorAll('*')].filter(e=>e.offsetParent&&e.children.length===0&&/선택 기간|\\d+일$/.test(e.innerText)).map(e=>e.innerText).slice(0,4)")
    print("선택 기간:", sel)
    ok = m.locator("button:has-text('확인') >> visible=true")
    print("확인 버튼", ok.count()); ok.last.click(); time.sleep(0.8)
    pick = m.locator("tr:has(th:has-text('기수 회계기간'))").first.locator(".WSC_LUXDatePicker")
    txt = lambda k: ".".join(pick.nth(k).locator("span[tabindex='0']").all_inner_texts())
    print("회계기간", txt(0), "~", txt(1), "기수", m.locator("#entCnt").input_value())
    m.screenshot(path=r"debug_explore\수임처등록\ready.png")

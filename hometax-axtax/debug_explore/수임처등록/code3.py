"""알림 '확인'(캡처 959,536 ÷1.127) 누르고 → 업종코드 칸 702004 → Enter, 반응 캡처. 생성 누르지 않음."""
import sys, time; sys.path.insert(0, r"C:\hometax-axtax")
from axtax_common import CDP, wehago_main
from playwright.sync_api import sync_playwright
K = 1.127
with sync_playwright() as p:
    m = wehago_main(p.chromium.connect_over_cdp(CDP).contexts[0])
    x, y = 959 / K, 536 / K
    t = m.evaluate("([x,y])=>{const e=document.elementFromPoint(x,y);return e.innerText.trim()}", [x, y]); print("자리:", t)
    assert t == "확인"; m.mouse.click(x, y); time.sleep(0.8)
    inp = m.locator("tr:has(th:has-text('업종코드'))").first.locator(".WSC_LUXPopover input[type=text]").first
    inp.click(timeout=5000); inp.fill("702004"); inp.press("Enter"); time.sleep(2.5)
    m.screenshot(path=r"debug_explore\수임처등록\code2.png")
    print("코드칸", inp.input_value(), "| 업태", m.locator("input[placeholder^='업태를']").first.input_value(), "| 업종", m.locator("input[placeholder^='업종을']").first.input_value())

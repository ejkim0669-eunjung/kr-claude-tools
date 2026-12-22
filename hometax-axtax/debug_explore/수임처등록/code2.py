"""업종코드 칸에 702004 넣고 Enter → 뜨는 코드도움 목록/칸 변화 읽기. 생성 누르지 않음."""
import sys, time; sys.path.insert(0, r"C:\hometax-axtax")
from axtax_common import CDP, wehago_main
from playwright.sync_api import sync_playwright
with sync_playwright() as p:
    m = wehago_main(p.chromium.connect_over_cdp(CDP).contexts[0])
    inp = m.locator("tr:has(th:has-text('업종코드'))").first.locator(".WSC_LUXPopover input[type=text]").first
    inp.click(); inp.fill("702004"); inp.press("Enter"); time.sleep(2.5)
    m.screenshot(path=r"debug_explore\수임처등록\code2.png")
    print("코드칸", inp.input_value(), "| 업태", m.locator("input[placeholder^='업태를']").first.input_value(), "| 업종", m.locator("input[placeholder^='업종을']").first.input_value())

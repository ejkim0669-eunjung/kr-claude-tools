"""코드도움 '확인(enter)' → 값 재확인 → '수임처 생성' → 뜬 창 캡처(뒤 확인창은 누르지 않음)."""
import sys, time; sys.path.insert(0, r"C:\hometax-axtax")
from axtax_common import CDP, wehago_main
from playwright.sync_api import sync_playwright
with sync_playwright() as p:
    m = wehago_main(p.chromium.connect_over_cdp(CDP).contexts[0])
    b = m.locator("button:has-text('확인(enter)') >> visible=true"); assert b.count() == 1, b.count()
    b.first.click(); time.sleep(1)
    inp = m.locator("tr:has(th:has-text('업종코드'))").first.locator(".WSC_LUXPopover input[type=text]").first
    pick = m.locator("tr:has(th:has-text('기수 회계기간'))").first.locator(".WSC_LUXDatePicker")
    txt = lambda k: ".".join(pick.nth(k).locator("span[tabindex='0']").all_inner_texts())
    print("코드", inp.input_value(), "| 업태", m.locator("input[placeholder^='업태를']").first.input_value(), "| 업종", m.locator("input[placeholder^='업종을']").first.input_value(),
          "| 기간", txt(0), "~", txt(1), "| 개업", m.locator("#openDate .fakeinput").inner_text(), "| 서비스", m.locator("#serviceType").inner_text())
    assert txt(0) == "2026.12.04" and txt(1) == "2026.12.31" and inp.input_value() == "702004"
    m.locator("button:has-text('수임처 생성') >> visible=true").first.click(); time.sleep(4)
    m.screenshot(path=r"debug_explore\수임처등록\after2.png")
    print("신규생성 창 보임:", m.locator("h1:has-text('수임처 신규생성') >> visible=true").count(), m.locator("text=수임처 신규생성 >> visible=true").count())

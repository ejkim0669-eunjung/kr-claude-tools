"""선앤선 줄 hover → 보이는 버튼 목록, 태그 글자 클릭해 창 뜨는지 캡처(저장 안 함)."""
import sys, time; sys.path.insert(0, r"C:\hometax-axtax")
from axtax_common import CDP, wehago_main
from wehago_new_client_axtax import search_count
from playwright.sync_api import sync_playwright
with sync_playwright() as p:
    m = wehago_main(p.chromium.connect_over_cdp(CDP).contexts[0])
    assert search_count(m, "6118803751") == 1
    row = m.locator("li:has-text('611-88-03751') >> visible=true").first
    row.locator("text=611-88-03751").hover(); time.sleep(0.8)
    print("버튼:", row.locator("button >> visible=true").all_inner_texts())
    t = row.locator("text=김은정법인 >> visible=true")
    print("태그 글자 요소", t.count(), t.first.evaluate("e=>e.tagName+'|'+e.className"))
    t.first.click(); time.sleep(1.5)
    print("태그등록 창:", m.locator("text=태그등록 >> visible=true").count())
    m.screenshot(path=r"debug_explore\수임처등록\tagedit1.png")

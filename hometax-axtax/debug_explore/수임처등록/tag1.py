"""읽기만: '김은정법인' 태그 검색 건수 + 선앤선 검색 뒤 카드/목록 모양 캡처."""
import sys, time; sys.path.insert(0, r"C:\hometax-axtax")
from axtax_common import CDP, wehago_main, SEARCH_PH
from playwright.sync_api import sync_playwright
with sync_playwright() as p:
    m = wehago_main(p.chromium.connect_over_cdp(CDP).contexts[0])
    box = m.get_by_placeholder(SEARCH_PH).first
    for k in ("김은정법인", "선앤선"):
        box.fill(k); box.press("Enter"); time.sleep(3)
        print(k, "→", m.locator("text=/담당 수임처/ >> visible=true").first.inner_text().replace("\n", " ")[:20]); time.sleep(1)
    m.mouse.wheel(0, 700); time.sleep(1)
    m.screenshot(path=r"debug_explore\수임처등록\tag1.png")

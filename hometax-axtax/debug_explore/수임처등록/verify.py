"""완료 알림 '확인'(959,514 ÷1.127) → 메인 검색 사업자번호·상호로 재조회."""
import sys, time; sys.path.insert(0, r"C:\hometax-axtax")
from axtax_common import CDP, wehago_main, SEARCH_PH
from playwright.sync_api import sync_playwright
K = 1.127
with sync_playwright() as p:
    m = wehago_main(p.chromium.connect_over_cdp(CDP).contexts[0])
    x, y = 959 / K, 514 / K
    t = m.evaluate("([x,y])=>document.elementFromPoint(x,y).innerText.trim()", [x, y]); print("자리:", t)
    if t == "확인": m.mouse.click(x, y); time.sleep(2)
    print("신규생성 창 보임:", m.locator("h1:has-text('수임처 신규생성') >> visible=true").count())
    box = m.get_by_placeholder(SEARCH_PH).first
    for k in ("611-88-03751", "선앤선"):
        box.fill(k); box.press("Enter"); time.sleep(3)
        print(k, "→", m.locator("text=/담당 수임처/ >> visible=true").first.inner_text().replace("\n", " ")[:20]); time.sleep(2)
    m.screenshot(path=r"debug_explore\수임처등록\verify.png")

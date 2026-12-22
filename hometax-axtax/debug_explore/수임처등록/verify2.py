import sys, time; sys.path.insert(0, r"C:\hometax-axtax")
from axtax_common import CDP, wehago_main, SEARCH_PH
from playwright.sync_api import sync_playwright
with sync_playwright() as p:
    m = wehago_main(p.chromium.connect_over_cdp(CDP).contexts[0])
    bs = m.locator("button:text-is('확인') >> visible=true")
    near = [i for i in range(bs.count()) if (b := bs.nth(i).bounding_box()) and 400 < b["y"] < 500 and 780 < b["x"] < 900]
    print("완료창 확인 후보", near)
    if len(near) == 1: bs.nth(near[0]).click(); time.sleep(2)
    print("신규생성 창 보임:", m.locator("h1:has-text('수임처 신규생성') >> visible=true").count())
    box = m.get_by_placeholder(SEARCH_PH).first
    for k in ("6118803751", "611-88-03751", "선앤선"):
        box.fill(k); box.press("Enter"); time.sleep(3)
        print(k, "→", m.locator("text=/담당 수임처/ >> visible=true").first.inner_text().replace("\n", " ")[:20]); time.sleep(2)
    m.screenshot(path=r"debug_explore\수임처등록\verify.png")

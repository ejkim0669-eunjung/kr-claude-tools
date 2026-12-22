"""열린 달력(시작 칸)에서 왼쪽 2026.12 의 4 → 31 을 locator 로 누르고 매번 칸 값 읽기. 달력 확인은 아직."""
import sys, time; sys.path.insert(0, r"C:\hometax-axtax")
from axtax_common import CDP, wehago_main
from playwright.sync_api import sync_playwright
with sync_playwright() as p:
    m = wehago_main(p.chromium.connect_over_cdp(CDP).contexts[0])
    pick = m.locator("tr:has(th:has-text('기수 회계기간'))").first.locator(".WSC_LUXDatePicker")
    txt = lambda k: ".".join(pick.nth(k).locator("span[tabindex='0']").all_inner_texts())
    head = m.locator("text='2026.12' >> visible=true").first.bounding_box()
    print("왼쪽 달력 머리", head)
    for t in ("4", "31"):
        cs = m.locator(f"text='{t}' >> visible=true")
        boxes = [(i, cs.nth(i).bounding_box()) for i in range(cs.count())]
        # 왼쪽 달력: 머리 x±130, 아래 60~200px
        cand = [(i, b) for i, b in boxes if b and abs(b["x"] - head["x"]) < 140 and 40 < b["y"] - head["y"] < 200]
        print(t, "후보", [(i, round(b["x"]), round(b["y"])) for i, b in cand])
        i = cand[0][0] if t == "4" else cand[-1][0]
        cs.nth(i).click(); time.sleep(0.7); print("  →", txt(0), "~", txt(1))
    m.screenshot(path=r"debug_explore\수임처등록\cal4.png")

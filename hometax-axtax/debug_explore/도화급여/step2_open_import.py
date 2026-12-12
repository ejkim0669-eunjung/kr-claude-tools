# -*- coding: utf-8 -*-
"""열려 있는 지급일자 창에서 11/25 줄(0번) 고르기 → 확인 → 조회 → 기능 > 엑셀 불러오기. 뜨는 것만 본다(파일 안 넣음)."""
import sys, os
sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
OUT = os.path.dirname(os.path.abspath(__file__))
DRAG = ".WSC_LUXDraggableDialog:visible"
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp("http://127.0.0.1:9333").contexts[0]
    sa = [pg for pg in c.pages if "SWSA0101" in pg.url][0]
    d = sa.locator(DRAG).filter(has_text="지급일자").filter(has_text="추가입력")
    if d.count() != 1:
        sys.exit("지급일자 창이 없음")
    dpr = sa.evaluate("devicePixelRatio")
    box = d.locator("canvas").first.bounding_box()
    sa.mouse.click(box["x"] + 60, box["y"] + (35 + 35 * 0.5) / dpr); sa.wait_for_timeout(500)
    d.locator("button.SAOverConfirm", has_text="확인").click(); sa.wait_for_timeout(2500)
    with sa.expect_response(lambda r: "/swsa0101/pay/" in r.url, timeout=20000) as rr:
        sa.get_by_role("button", name="조회", exact=True).click()
    sa.wait_for_timeout(1500)
    j = rr.value.json()
    print("조회 지급일:", {str(x.get("dt_pay")) for x in j.get("data_1", [])}, "줄 수:", len(j.get("data_1", [])))
    print("화면 조건:", sa.locator("span.fakeinput:visible").all_inner_texts()[:3])
    fc = []
    sa.on("filechooser", lambda f: fc.append(f))
    sa.locator("button#collect").click(); sa.wait_for_timeout(1200)
    sa.locator("li", has_text="엑셀 불러오기").last.click(); sa.wait_for_timeout(3000)
    print("파일선택창:", bool(fc))
    sa.screenshot(path=os.path.join(OUT, "불러오기창.png"))
    dl = sa.locator(DRAG)
    for i in range(dl.count()):
        print("--- 창", i, dl.nth(i).inner_text()[:600])

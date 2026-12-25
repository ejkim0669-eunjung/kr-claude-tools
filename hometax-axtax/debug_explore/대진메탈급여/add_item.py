# -*- coding: utf-8 -*-
"""★쓰기(2026-12-23, 사용자 '지원금은 따로 표기해줘'): 대진메탈 공제등록 마지막 빈 줄에 '국민연금 두루누리' 추가. 이미 있으면 안 함."""
import sys, os
sys.path.insert(0, r"C:\hometax-axtax"); sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
from wehago_paystmt_sheet_axtax import open_screen
from wehago_payroll_check_axtax import CDP
OUT = os.path.dirname(os.path.abspath(__file__)); NEW = "국민연금 두루누리"
DLG = ".WSC_LUXDraggableDialog:visible, .WSC_LUXDialog:visible, ._isDialog:visible"
def open_tab(sa):
    sa.get_by_role("button", name="수당/공제등록").click(); sa.wait_for_timeout(3000)
    with sa.expect_response(lambda r: "func/gongje" in r.url and r.request.method == "GET", timeout=10000) as rr:
        sa.get_by_text("공제등록", exact=True).last.click()
    sa.wait_for_timeout(2000)
    return [(x["cd_deduct"], x["nm_deduct"], x["fg_deduct"], x["yn_paychoice"]) for x in rr.value.json()]
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(CDP).contexts[0]
    main = [g for g in c.pages if "wehago.com/#/main" in g.url][0]
    sa, why = open_screen(c, main, "7278103528", "대진메탈")
    if not sa: sys.exit(why)
    try:
        cur = open_tab(sa); print("전:", len(cur), "개")
        if any(x[1] == NEW for x in cur): sys.exit(f"이미 있음 {[x for x in cur if x[1] == NEW]}")
        sa.on("request", lambda r: r.method != "GET" and "swsa" in r.url and print("쓰기:", r.method, r.url.split("?")[0][-50:], (r.post_data or "")[:400]))
        cv = [b for b in (x.bounding_box() for x in sa.locator(DLG).filter(has_text="수당 및 공제등록").locator("canvas").all()) if b and b["width"] > 300][0]
        k = cv["width"] / 844; print("표:", cv, "배율", round(k, 3))   # 사진에서 잰 표 폭 844, 빈 줄 = 위에서 299
        sa.mouse.dblclick(cv["x"] + 299 * k, cv["y"] + 299 * k); sa.wait_for_timeout(800)
        sa.keyboard.insert_text(NEW); sa.wait_for_timeout(500); sa.screenshot(path=os.path.join(OUT, "추가0.png"))
        sa.keyboard.press("Enter"); sa.wait_for_timeout(1500); sa.screenshot(path=os.path.join(OUT, "추가1.png"))
        sa.mouse.click(cv["x"] + 538 * k, cv["y"] + 299 * k); sa.wait_for_timeout(1200)   # 유형 칸 ▼
        sa.screenshot(path=os.path.join(OUT, "추가1b.png"))
        o = [x for x in sa.get_by_text("0.무구분", exact=True).all() + sa.get_by_text("0. 무구분", exact=True).all() if x.is_visible()]
        print("목록에서 무구분:", len(o))
        if len(o) == 1: o[0].click()
        else: sa.keyboard.type("0")
        sa.wait_for_timeout(800); sa.keyboard.press("Enter"); sa.wait_for_timeout(1500)
        sa.wait_for_timeout(1500); sa.screenshot(path=os.path.join(OUT, "추가2.png"))
        print("창:", [d.inner_text()[:100].replace("\n", " / ") for d in sa.locator(DLG).all()])
        d = sa.locator(DLG).filter(has_text="수당 및 공제등록")
        d.get_by_role("button", name="확인", exact=True).click(); sa.wait_for_timeout(2500)
        print("확인 뒤 창:", [x.inner_text()[:120].replace("\n", " / ") for x in sa.locator(DLG).all()])
        if not sa.locator(DLG).count():
            now = open_tab(sa); print("후:", len(now), "개", [x for x in now if x not in cur], "기존 그대로:", all(x in now for x in cur))
    finally: sa.close()

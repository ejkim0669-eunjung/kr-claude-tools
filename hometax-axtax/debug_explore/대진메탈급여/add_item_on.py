# -*- coding: utf-8 -*-
"""★쓰기(2026-12-23, 사용자 '지원금은 따로 표기해줘'): 대진메탈 공제등록 607 '국민연금 두루누리' 줄의 '급여' 칸 O (add_item.py 다음)."""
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
        cur = open_tab(sa); me = [x for x in cur if x[1] == NEW]
        if len(me) != 1 or cur[-1] != me[0] or me[0][3] == "1": sys.exit(f"할 일 없음/이상 {me}")
        sa.on("request", lambda r: r.method != "GET" and "swsa" in r.url and print("쓰기:", r.method, r.url.split("?")[0][-40:], (r.post_data or "")[:200]))
        cv = [b for b in (x.bounding_box() for x in sa.locator(DLG).filter(has_text="수당 및 공제등록").locator("canvas").all()) if b and b["width"] > 300][0]
        k = cv["width"] / 844; y = cv["y"] + 267.6 * k
        sa.mouse.click(cv["x"] + 580 * k, y); sa.wait_for_timeout(700)
        sa.mouse.click(cv["x"] + 606 * k, y); sa.wait_for_timeout(1000)
        sa.screenshot(path=os.path.join(OUT, "급여칸.png"))
        o = [x for x in sa.get_by_text(__import__("re").compile(r"^\s*\d?\.?\s*(여|O|○)\s*$")).all() if x.is_visible()]
        print("목록:", [x.inner_text() for x in o])
        if len(o) != 1: sys.exit("고를 줄이 하나가 아님 — 멈춤")
        o[0].click(); sa.wait_for_timeout(500); sa.keyboard.press("Enter"); sa.wait_for_timeout(1500)
        sa.screenshot(path=os.path.join(OUT, "급여칸2.png"))
        sa.locator(DLG).filter(has_text="수당 및 공제등록").get_by_role("button", name="확인", exact=True).click(); sa.wait_for_timeout(2500)
        now = open_tab(sa); print("후:", now[-1], "다른 항목 그대로:", now[:-1] == cur[:-1])
    finally: sa.close()

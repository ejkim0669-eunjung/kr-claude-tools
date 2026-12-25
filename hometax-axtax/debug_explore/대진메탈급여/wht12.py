# -*- coding: utf-8 -*-
"""대진메탈 원천징수이행상황신고서 2026.12 (2026-12-23). 인자 없음 = 11·12월 읽기만. --apply = ★저장·마감.
A01(간이세액)이 대장(인원·과세지급·소득세)과 같을 때만 마감. 저장본이 다르면 손조정 없을 때만 새로불러오기."""
import sys, os, openpyxl
sys.path.insert(0, r"C:\hometax-axtax"); sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
from wehago_paystmt_sheet_axtax import open_screen
from wehago_payroll_check_axtax import CDP
from dohwa_payroll_check_axtax import nav
from dohwa_payroll_wehago_axtax import manual_adjust
import wehago_interest_wht_axtax as W
OUT = os.path.dirname(os.path.abspath(__file__))
ws = openpyxl.load_workbook(os.path.join(OUT, "발송))(주)대진메탈_2026년 12월 급여대장.xlsx"), data_only=True)["급여작업"]
want = (sum(1 for r in range(8, 29) if ws[f"C{r}"].value), round(ws["AC29"].value - ws["U29"].value), round(ws["AJ29"].value))   # 차량유지비 = 미제출비과세
show = lambda w: {k: (x.get("num_incompay"), x.get("am_totincom"), x.get("am_incomrtntax")) for k, x in w["rows"].items()}
last = {}
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(CDP).contexts[0]
    main = [g for g in c.pages if "wehago.com/#/main" in g.url][0]
    sa, why = open_screen(c, main, "7278103528", "대진메탈")
    if not sa: sys.exit(why)
    try:
        def keep(r):
            if r.url.split("?")[0].rstrip("/").endswith("swta0101") and r.request.method == "GET":
                try: last["j"] = r.json()
                except Exception: pass
        sa.on("response", keep)
        def ask(m, k):
            nav(sa, "SWYM0101"); nav(sa, "SWTA0101"); return W.wht_query(sa, m, k)
        def ok(w):
            a = w["rows"].get("A01") or {}
            return tuple(int(a.get(k) or 0) for k in ("num_incompay", "am_totincom", "am_incomrtntax")) == want
        w = ask(11, True); print("11월 저장", w["saved"], "마감", w["close"], show(w))
        w = ask(12, True); print("12월 저장", w["saved"], "마감", w["close"], show(w)); print("대장 기준 A01:", want, "같음" if ok(w) else "다름", "손조정:", manual_adjust(last.get("j") or {}))
        sa.screenshot(path=os.path.join(OUT, "신고서12.png"))
        if "--apply" in sys.argv:
            if w["close"]: sys.exit("이미 마감됨")
            if w["saved"] and not ok(w):
                if manual_adjust(last["j"]): sys.exit("저장본에 손조정 있음 — 멈춤")
                w = ask(12, False); print("새로불러오기:", show(w))
            if not ok(w): sys.exit("A01 이 대장과 다름 — 마감 안 함")
            nav(sa, "SWYM0101"); nav(sa, "SWTA0101"); W.do_wht(sa, 12, True)
            w = ask(12, True); print("마감 뒤 재조회: 마감", w["close"], "A01 같음", ok(w), show(w))
            sa.screenshot(path=os.path.join(OUT, "신고서12_마감.png"))
    finally: sa.close()

# -*- coding: utf-8 -*-
"""대진메탈(사회보험 명단 밖) 위하고 12월 급여대장 PDF 저장(화면 40초 사용). 인자 --print = 저장된 PDF 를 삼성 1부."""
import sys, os, time
sys.path.insert(0, r"C:\hometax-axtax"); sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
import pdfplumber
import wehago_payroll_ledger_axtax as L
P = os.path.join(os.path.dirname(os.path.abspath(__file__)), "대진메탈_12월분 급여대장.pdf")
if "--print" in sys.argv:
    print(L.print_pdf(P)); sys.exit()
assert not L._wins(L.PRINT_TITLE), "인쇄 창이 이미 열려 있음"
if os.path.exists(P): os.remove(P)
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(L.CDP).contexts[0]
    sa, info = L.open_print(c, L.main_tab(c), "7278103528", 2026, 12)
    if not sa: sys.exit(info)
    try:
        win = L._wait_win(L.PRINT_TITLE, 25); assert win, "인쇄 창이 안 뜸"
        win = max(win, key=lambda v: v[3]); time.sleep(2)
        L._click(win[1] + L.P_TITLE[0], win[2] + L.P_TITLE[1]); L.save_pdf(win, P)
        print("검사(제목·상호, 쪽, 방향):", L.check_pdf(P, "2026년12월분급여대장", "대진메탈"))
        with pdfplumber.open(P) as pdf:
            for i, g in enumerate(pdf.pages):
                xs = [w for w in g.extract_words()]
                print(i + 1, "쪽 글자 범위", round(min(w["x0"] for w in xs)), round(max(w["x1"] for w in xs)), "/ 종이", round(g.width), "| 아래", round(max(w["bottom"] for w in xs)), "/", round(g.height))
                g.to_image(resolution=110).original.save(P.replace(".pdf", f"_{i+1}.png"))
    finally:
        w2 = L._wins(L.PRINT_TITLE)
        if w2:
            v = max(w2, key=lambda v: v[3]); L._click(v[1] + L.P_CLOSE[0], v[2] + L.P_CLOSE[1])
        sa.close()

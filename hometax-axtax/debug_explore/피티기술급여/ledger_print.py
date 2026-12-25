# -*- coding: utf-8 -*-
"""도화기술·피티솔루션(사회보험 명단 밖) 위하고 급여대장 PDF 저장(곳마다 화면 ~40초 사용).
python -I ledger_print.py YYYY-MM "저장 폴더"        저장 + 제목·상호·이름 검사
python -I ledger_print.py YYYY-MM "저장 폴더" --print  저장된 PDF 를 삼성 1부씩"""
import sys, os, time
sys.path.insert(0, r"C:\hometax-axtax"); sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
import pdfplumber
import wehago_payroll_ledger_axtax as L
FIRMS = {"도화기술": "7458601353", "피티솔루션": "2208789269"}
y, m = map(int, sys.argv[1].split("-")); D = sys.argv[2]; t0 = time.time()
path = lambda f: os.path.join(D, f"{f}_{m}월분 위하고 급여대장.pdf")
if "--print" in sys.argv:
    for f in FIRMS: print(f, L.print_pdf(path(f)), flush=True)
    sys.exit()
assert not L._wins(L.PRINT_TITLE), "인쇄 창이 이미 열려 있음"
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(L.CDP).contexts[0]
    for f, biz in FIRMS.items():
        P = path(f)
        if os.path.exists(P): print(f, "이미 있음 — 건너뜀"); continue
        sa, info = L.open_print(c, L.main_tab(c), biz, y, m)
        if not sa: sys.exit(f"{f}: {info}")
        try:
            win = L._wait_win(L.PRINT_TITLE, 25); assert win, "인쇄 창이 안 뜸"
            win = max(win, key=lambda v: v[3]); time.sleep(2)
            L._click(win[1] + L.P_TITLE[0], win[2] + L.P_TITLE[1]); L.save_pdf(win, P)
            print(f, "검사(제목·상호, 쪽, 방향):", L.check_pdf(P, f"{y}년{m}월분급여대장", f), flush=True)
            with pdfplumber.open(P) as pdf:
                for i, g in enumerate(pdf.pages):
                    g.to_image(resolution=90).original.save(os.path.join(os.path.dirname(os.path.abspath(__file__)), f"위하고_{f}_{i+1}.png"))
        finally:
            w2 = L._wins(L.PRINT_TITLE)
            if w2:
                v = max(w2, key=lambda v: v[3]); L._click(v[1] + L.P_CLOSE[0], v[2] + L.P_CLOSE[1])
            sa.close()
print(f"[시간] {time.time()-t0:.0f}초")

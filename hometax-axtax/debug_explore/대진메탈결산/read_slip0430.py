# -*- coding: utf-8 -*-
"""읽기만: 2026(03기) 대진메탈 SmartA 탭에서 일반전표 기간 조회 → slip_2026_MMDD.json (기수는 안 바꿈)"""
import sys, os, re, json
HERE = os.path.dirname(os.path.abspath(__file__)); sys.path.insert(0, os.path.dirname(os.path.dirname(HERE))); sys.stdout.reconfigure(encoding="utf-8")
import wehago_research_salary_axtax as w, wehago_invest_check_axtax as inv
from playwright.sync_api import sync_playwright
a, b = (sys.argv[1:3] + ["0430", "0430"])[:2] if len(sys.argv) > 1 else ("0430", "0430")
with sync_playwright() as p:
    real = p.chromium.connect_over_cdp(w.CDP).contexts[0]
    t = [x for x in real.pages if re.search(r"#/smarta/account(\?|$)", x.url) and "대진메탈" in x.locator("body").inner_text()[:3000] and "2026.01.01" in inv.hdr(x)]
    if not t: raise SystemExit("2026 대진메탈 홈 탭 없음")
    sa = t[-1]
    w.firm_tab = lambda c, kind: (sa, False)
    sa = w.open_slip(real)
    if "2026.01.01" not in inv.hdr(sa): raise SystemExit("머리가 2026 아님")
    rows = w.show_period(sa, a, b)
    json.dump(rows, open(os.path.join(HERE, f"slip_2026_{a}_{b}.json"), "w", encoding="utf-8"), ensure_ascii=False, default=str)
    print("줄", len(rows))

# -*- coding: utf-8 -*-
"""대진메탈 결산 입력폼용 위하고 읽기(읽기만): 2026 결산자료입력 1~9월 그리드 + 2025 일반전표(감가상각 결산분개) → json"""
import sys, os, json
HERE = os.path.dirname(os.path.abspath(__file__)); ROOT = os.path.dirname(os.path.dirname(HERE))
sys.path.insert(0, ROOT); sys.stdout.reconfigure(encoding="utf-8")
import settlement_check_axtax as s, wehago_research_salary_axtax as w, wehago_invest_check_axtax as inv
from playwright.sync_api import sync_playwright
FIRM, N, Y = "대진메탈", int(sys.argv[1]) if len(sys.argv) > 1 else 9, 2026
w.FIRM = FIRM
with sync_playwright() as p:
    real = p.chromium.connect_over_cdp(s.CDP).contexts[0]
    m0 = [x for x in real.pages if x.url.startswith("https://www.wehago.com/#/main")][0]
    class C:   # 위하고 메인 탭이 여러 개라 첫 탭 하나만 보이게 (다른 탭은 안 건드림)
        pages = property(lambda self: [x for x in real.pages if not x.url.startswith("https://www.wehago.com/#/main") or x == m0])
        def __getattr__(self, k): return getattr(real, k)
    c = C()
    gf = os.path.join(HERE, f"grid_{Y}_{N}.json")
    if not os.path.exists(gf):
        grid, _ = s.wehago_read(c, s.find_biz(FIRM), N, Y)
        json.dump(grid, open(gf, "w", encoding="utf-8"), ensure_ascii=False)
    print("결산자료입력", len(json.load(open(gf, encoding="utf-8"))), "줄")
    try:
        inv.set_year(c, Y - 1)
        sa = w.open_slip(c)
        rows = w.show_period(sa, "0101", "1231")
        json.dump(rows, open(os.path.join(HERE, f"slip_{Y-1}.json"), "w", encoding="utf-8"), ensure_ascii=False, default=str)
        print(f"{Y-1} 일반전표", len(rows), "줄")
    finally:
        inv.set_year(c, Y); print("기수 올해로 돌림")

# -*- coding: utf-8 -*-
"""읽기만: 대진메탈 2025 기수로 바꿔 일반전표 1/1~12/31 → slip_2025.json, 끝나면 2026 기수로 돌림"""
import sys, os, json
HERE = os.path.dirname(os.path.abspath(__file__)); sys.path.insert(0, os.path.dirname(os.path.dirname(HERE))); sys.stdout.reconfigure(encoding="utf-8")
import wehago_research_salary_axtax as w, wehago_invest_check_axtax as inv
from playwright.sync_api import sync_playwright
with sync_playwright() as p:
    real = p.chromium.connect_over_cdp(w.CDP).contexts[0]
    sa0 = [x for x in real.pages if "smarta.wehago.com/#/smarta/account" in x.url and "대진메탈" in x.locator("body").inner_text()[:3000]][0]
    w.firm_tab = lambda c, kind: (sa0, False)   # 대진메탈 탭이 여러 개 열려 있음 — 첫 탭만 씀
    try:
        inv.set_year(real, 2025)
        sa = w.open_slip(real)
        if "2025.01.01" not in inv.hdr(sa): raise SystemExit("머리가 2025 아님: " + inv.hdr(sa))
        rows = w.show_period(sa, "0101", "1231")
        json.dump(rows, open(os.path.join(HERE, "slip_2025.json"), "w", encoding="utf-8"), ensure_ascii=False, default=str)
        print("2025 일반전표", len(rows), "줄")
    finally:
        inv.set_year(real, 2026); print("기수 돌림:", inv.hdr(sa0))

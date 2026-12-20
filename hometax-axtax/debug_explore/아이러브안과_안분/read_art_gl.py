# -*- coding: utf-8 -*-
"""읽기만: 아이러브아트센터 일반전표 2025(기수 바꿨다 되돌림)·2026 → art_gl_2025.json / art_gl_2026.json (수도료 찾기)"""
import sys, os, json
HERE = os.path.dirname(os.path.abspath(__file__)); sys.path.insert(0, os.path.dirname(os.path.dirname(HERE))); sys.stdout.reconfigure(encoding="utf-8")
import ilove_slip_axtax as S, wehago_research_salary_axtax as w, wehago_invest_check_axtax as inv
from playwright.sync_api import sync_playwright
S.FIRM = "아이러브아트센터"
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(S.CDP).contexts[0]
    sa0, _ = S.open_screen(c); w.firm_tab = lambda c, kind: (sa0, False)
    try:
        for y in (2025, 2026):
            inv.set_year(c, y)
            sa = w.open_slip(c)
            if f"{y}.01.01" not in inv.hdr(sa): raise SystemExit("머리 다름: " + inv.hdr(sa))
            rows = w.show_period(sa, "0101", "1231")
            json.dump(rows, open(os.path.join(HERE, f"art_gl_{y}.json"), "w", encoding="utf-8"), ensure_ascii=False, default=str)
            print(y, "일반전표", len(rows), "줄")
    finally:
        inv.set_year(c, 2026); print("기수:", inv.hdr(sa0)); sa0.close()

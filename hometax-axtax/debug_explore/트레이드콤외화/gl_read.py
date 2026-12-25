# -*- coding: utf-8 -*-
"""조사용(읽기만): 트레이드콤코리아 일반전표 기간 줄 → json. 사용: python -I gl_read.py 0901 0930"""
import os, sys, json
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__)))))
sys.stdout.reconfigure(encoding="utf-8")
import wehago_research_salary_axtax as W
from playwright.sync_api import sync_playwright
W.FIRM = "트레이드콤코리아"
a, b = sys.argv[1], sys.argv[2]
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(W.CDP).contexts[0]
    sa = W.open_slip(c)
    rows = W.show_period(sa, a, b)
    out = os.path.join(os.path.dirname(os.path.abspath(__file__)), f"gl_{a}_{b}.json")
    json.dump(rows, open(out, "w", encoding="utf-8"), ensure_ascii=False)
    print(len(rows), "줄 →", out, "| 칸:", sorted(rows[0].keys()) if rows else None)

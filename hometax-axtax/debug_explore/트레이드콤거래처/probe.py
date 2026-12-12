# -*- coding: utf-8 -*-
"""트레이드콤 코리아 10월 일반전표 외상매출금(108xx) 줄 읽기만 → rows.json"""
import sys, os, json
sys.path.insert(0, r"C:\hometax-axtax")
import wehago_research_salary_axtax as W
from playwright.sync_api import sync_playwright
W.FIRM = sys.argv[1] if len(sys.argv) > 1 else "트레이드콤"
out = os.path.dirname(os.path.abspath(__file__))
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(W.CDP).contexts[0]
    sa = W.open_slip(c)
    sa.bring_to_front()
    rows = W.show_period(sa, *(sys.argv[2:4] or ("1001", "1031")))
    json.dump(rows, open(os.path.join(out, f"rows_{sys.argv[2] if len(sys.argv)>2 else 1001}.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=0)
    ar = [r for r in rows if str(r.get("cd_acctit", "")).startswith("108")]
    print("전체줄", len(rows), "외상매출금줄", len(ar), "거래처빈줄", sum(1 for r in ar if not r.get("cd_trade")))

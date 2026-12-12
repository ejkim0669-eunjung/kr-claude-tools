# -*- coding: utf-8 -*-
"""트레이드콤 위하고 매입매출장(SABK0116) 기본 조회 → sales.json (읽기만)"""
import sys, json, collections
sys.path.insert(0, r"C:\hometax-axtax")
import wehago_card_cash_match_axtax as wm, wehago_research_salary_axtax as W
from playwright.sync_api import sync_playwright
W.FIRM = "트레이드콤"
with sync_playwright() as p:
    ctx = p.chromium.connect_over_cdp(wm.CDP).contexts[0]
    main = [x for x in ctx.pages if x.url.startswith("https://www.wehago.com/#/main")][0]
    rows, post = wm.query_wehago(ctx, main, W.biz_no())
json.dump({"post": post, "rows": rows}, open("sales.json", "w", encoding="utf-8"), ensure_ascii=False)
print("조건", {k: v for k, v in post.items() if "da" in k.lower() or "dt" in k.lower()})
print("줄", len(rows), "칸", sorted(rows[0].keys()) if rows else None)
print(collections.Counter((r.get("ty_col"), str(r.get("dm_gubun"))[:6]) for r in rows).most_common(30))

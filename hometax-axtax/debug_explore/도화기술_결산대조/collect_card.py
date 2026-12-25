# -*- coding: utf-8 -*-
"""★쓰기(apply): 도화기술 신용카드 매입(홈택스)만 수집 — wehago_collect_axtax.run_one 그대로, 항목만 1개·여신 건너뜀.
사용: python -I collect_card.py 2026-12-01 2026-12-24 dry|apply|check"""
import sys, datetime
sys.path.insert(0, r"C:\hometax-axtax")
import wehago_collect_axtax as C, wehago_research_salary_axtax as W
from playwright.sync_api import sync_playwright
C.ITEMS = [x for x in C.ITEMS if x[0] == "신용카드 매입(홈택스)"]; assert len(C.ITEMS) == 1
def no_yeosin(*a): raise C.Fail("이번엔 카드 매입만")
C.yeosin = no_yeosin
W.FIRM = "도화기술"; s, e = map(datetime.date.fromisoformat, sys.argv[1:3]); mode = sys.argv[3]; assert mode in ("dry", "apply", "check")
with sync_playwright() as p:
    ctx = p.chromium.connect_over_cdp(C.CDP).contexts[0]
    m = [x for x in ctx.pages if x.url.startswith("https://www.wehago.com/#/main")]; assert len(m) == 1, "위하고 메인 탭"
    print(C.run_one(ctx, m[0], W.biz_no(), s, e, mode == "dry", mode == "check", W.FIRM))

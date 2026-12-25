# -*- coding: utf-8 -*-
"""읽기만: 회사 결산자료입력 1~12월 + 매입매출장 → 다시읽기_<상호>.json (settlement_check_axtax 부품). 인자: 상호"""
import sys, os, json
sys.path.insert(0, r"C:\hometax-axtax"); sys.stdout.reconfigure(encoding="utf-8")
import settlement_check_axtax as S, wehago_research_salary_axtax as W
from playwright.sync_api import sync_playwright
FIRM = W.FIRM = sys.argv[1]; biz = W.biz_no(); assert biz == S.find_biz(FIRM)
base = S.plan; S.plan = lambda n: base(11) + [("12월", 12, 12, None)]
with sync_playwright() as p:
    ctx = p.chromium.connect_over_cdp(S.CDP).contexts[0]
    for t in [x for x in ctx.pages if "smarta.wehago.com/#/smarta/account/SABK0102" in x.url and FIRM in x.title()]: t.close()   # 앞 단계가 연 전표 탭
    old = set(ctx.pages); grid, lines = S.wehago_read(ctx, biz, 12, 2026)
    for t in set(ctx.pages) - old:
        if "smarta.wehago.com/#/smarta/account" in t.url: t.close()
json.dump({"grid": grid, "lines": lines}, open(os.path.join(os.path.dirname(os.path.abspath(__file__)), f"다시읽기_{FIRM}.json"), "w", encoding="utf-8"), ensure_ascii=False)
print(FIRM, "줄", len(grid), "매입매출", len(lines), lines[0])

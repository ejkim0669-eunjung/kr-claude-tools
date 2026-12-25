# -*- coding: utf-8 -*-
"""조회만: 도화기술 2026 1~12월 홈택스 합계표·카드·현금 ↔ 위하고 매입매출장·결산자료입력.
settlement_check_axtax 부품 그대로(본보기 엑셀 없이). 사용: python -I run.py wehago | hometax"""
import sys, os, json, datetime
sys.path.insert(0, r"C:\hometax-axtax")
import settlement_check_axtax as S
import wehago_research_salary_axtax as W
from playwright.sync_api import sync_playwright
HERE = os.path.dirname(os.path.abspath(__file__)); FIRM = W.FIRM = "도화기술"; N, Y = 12, 2026
day = f"{datetime.date.today():%Y%m%d}"
wf, hf = (os.path.join(HERE, f"{x}_{day}.json") for x in ("위하고", "홈택스"))
biz = W.biz_no(); assert biz == S.find_biz(FIRM), "두 명단의 사업자번호가 다름"
base = S.plan
S.plan = lambda n: base(11) + [("12월", 12, 12, None)]   # 12월은 진행 중이라 따로
if sys.argv[1] == "wehago":
    with sync_playwright() as p:
        ctx = p.chromium.connect_over_cdp(S.CDP).contexts[0]
        for t in [x for x in ctx.pages if "smarta.wehago.com/#/smarta/account/SABK0102" in x.url and FIRM in x.title()]: t.close()   # 앞 작업에서 연 탭
        grid, lines = S.wehago_read(ctx, biz, N, Y)
    json.dump({"grid": grid, "lines": lines}, open(wf, "w", encoding="utf-8"), ensure_ascii=False)
else:
    d = json.load(open(wf, encoding="utf-8")); grid, lines = d["grid"], d["lines"]
    wp = S.compare(grid, lines, {}, {"card": {}, "cash": {}}, N, Y)[3]
    ht = S.hometax_read(biz, FIRM, N, Y, wp, hf)
    rows, rep, yellow, _ = S.compare(grid, lines, ht, S.card_cash(FIRM, N, Y), N, Y)
    print("\n".join(rep) or "모두 같음")

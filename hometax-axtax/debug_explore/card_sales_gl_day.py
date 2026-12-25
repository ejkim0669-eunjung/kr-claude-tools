# -*- coding: utf-8 -*-
"""조사용(읽기만): 명단 N번 회사 일반전표 하루치 줄(전표번호·구분·계정·거래처·적요·금액 자릿수) — sq_sbguid 등 연결 칸도."""
import os, sys, json, re
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
sys.stdout.reconfigure(encoding="utf-8")
import wehago_research_salary_axtax as W, wehago_card_sales_axtax as M
from playwright.sync_api import sync_playwright
(idx, name, biz), = M.targets({int(sys.argv[1])})
W.FIRM = name
W.biz_no = lambda: biz
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(W.CDP).contexts[0]
    sa = W.open_slip(c)
    for md in sys.argv[2:]:
        rows = W.show_period(sa, md, md)
        for r in rows:
            print(md, r["no_acct"], r["ty_gubn"], r["cd_acctit"], r["nm_acctit"], r.get("cd_trade"), str(r.get("nm_trade"))[:12], r.get("nm_remark"),
                  len(str(int(r.get("mn_bungae1") or 0) + int(r.get("mn_bungae2") or 0))), "guid", r.get("sq_sbguid"), r.get("ty_copy"), r.get("ty_bizgb1"), r.get("nm_cardgb"))

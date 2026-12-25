# -*- coding: utf-8 -*-
"""조사용: 명단 N번 신용카드 매출 화면(SAAC0105, 여신·매출·0101~·전표상태 4가지)을 열어 둔다(닫지 않음). 읽기만."""
import os, sys
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
sys.stdout.reconfigure(encoding="utf-8")
import wehago_card_sales_axtax as M
from playwright.sync_api import sync_playwright
(idx, name, biz), = M.targets({int(sys.argv[1])})
with sync_playwright() as p:
    ctx = p.chromium.connect_over_cdp(M.A.CDP).contexts[0]
    main = [x for x in ctx.pages if x.url.startswith("https://www.wehago.com/#/main")][0]
    sa = M.A.open_smarta(ctx, main, biz, name)
    sc, _ = M.open_sales(ctx, sa)
    M.prepare(sc, "1001")
    print("열어 둠", len(M.read(sc)), "줄")

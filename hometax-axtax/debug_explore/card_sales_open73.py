# -*- coding: utf-8 -*-
"""조사용: 명단 N번 카드 매출 화면 열어 둠(삭제 상태 포함), 읽기만."""
import os, sys
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
sys.stdout.reconfigure(encoding="utf-8")
import wehago_card_sales_axtax as M
from playwright.sync_api import sync_playwright
(idx, name, biz), = M.targets({int(sys.argv[1])})
M.A.CC_STATES = set(M.A.CC_STATES) | {"삭제"}
with sync_playwright() as p:
    ctx = p.chromium.connect_over_cdp(M.A.CDP).contexts[0]
    main = [x for x in ctx.pages if x.url.startswith("https://www.wehago.com/#/main")][0]
    sa = M.A.open_smarta(ctx, main, biz, name)
    sc, _ = M.open_sales(ctx, sa)
    M.prepare(sc, "1101")
    print("열어 둠")

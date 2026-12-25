# -*- coding: utf-8 -*-
"""조사용(읽기만): 명단 N번 카드매출 화면을 열어 since 이후 줄 상태 출력하고 열어 둔다(keep) 또는 닫는다."""
import os, sys
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
sys.stdout.reconfigure(encoding="utf-8")
import wehago_card_sales_axtax as M
from playwright.sync_api import sync_playwright
(idx, name, biz), = M.targets({int(sys.argv[1])})
since = sys.argv[2]; keep = "keep" in sys.argv
with sync_playwright() as p:
    ctx = p.chromium.connect_over_cdp(M.A.CDP).contexts[0]
    main = [x for x in ctx.pages if x.url.startswith("https://www.wehago.com/#/main")][0]
    sa = M.A.open_smarta(ctx, main, biz, name)
    sc, _ = M.open_sales(ctx, sa)
    M.prepare(sc, "1001")
    for r in M.read(sc):
        if r["da"] >= since: print(r["key"], r["st"], r["ct"], r["tr"], r["remark"])
    if not keep:
        for x in {sc, sa}: x.close()

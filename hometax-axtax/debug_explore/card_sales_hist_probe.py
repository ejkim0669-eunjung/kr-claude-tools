# -*- coding: utf-8 -*-
"""조사용(읽기만): 신용카드 매출 화면의 전표확정 줄 (카드사, 카드사Code, 거래처Code, 거래처이름, 품명, 차변·대변) 묶음 수."""
import os, sys, collections
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
sys.stdout.reconfigure(encoding="utf-8")
import wehago_card_sales_axtax as M
from playwright.sync_api import sync_playwright
rows_arg = {int(x) for x in sys.argv[1:]}
with sync_playwright() as p:
    ctx = p.chromium.connect_over_cdp(M.A.CDP).contexts[0]
    main = [x for x in ctx.pages if x.url.startswith("https://www.wehago.com/#/main")][0]
    for idx, name, biz in M.targets(rows_arg):
        sa = M.A.open_smarta(ctx, main, biz, name)
        try:
            sc, _ = M.open_sales(ctx, sa)
            try:
                M.prepare(sc, "1001")
                rows = M.read(sc)
                period = M.A.mask(sc.locator("div.period_wrap").first.inner_text())
                c = collections.Counter((r["st"], r["da"][:6] if r["st"] != "2" else r["da"][:4], r["ctn"], r["ct"], r["tr"], r["trn"], r["remark"], r["cha"], r["dae"]) for r in rows)
                print(f"== 명단 {idx}번 기간 {period} 줄 {len(rows)}")
                for k, v in sorted(c.items(), key=str):
                    print(v, k)
            finally:
                sc.close()
        finally:
            sa.close()

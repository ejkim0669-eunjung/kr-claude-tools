# -*- coding: utf-8 -*-
"""조사용(읽기만): 신용카드 매출 화면 10/1 이후 줄 — 상태별 거래처코드 빈 줄·품명 빈 줄 수 (+ 아래 분개 적요는 못 봄)."""
import os, sys, collections
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
sys.stdout.reconfigure(encoding="utf-8")
import wehago_card_sales_axtax as M
from playwright.sync_api import sync_playwright
since = "20261001"
with sync_playwright() as p:
    ctx = p.chromium.connect_over_cdp(M.A.CDP).contexts[0]
    main = [x for x in ctx.pages if x.url.startswith("https://www.wehago.com/#/main")][0]
    for idx, name, biz in M.targets({int(x) for x in sys.argv[1:]}):
        sa = M.A.open_smarta(ctx, main, biz, name)
        try:
            sc, _ = M.open_sales(ctx, sa)
            try:
                M.prepare(sc, "1001")
                rows = [r for r in M.read(sc) if r["da"] >= since]
                c = collections.Counter((r["st"], r["da"][:6], bool(r["tr"]), r["remark"] or "(빈칸)", bool(r["ct"])) for r in rows)
                print(f"== 명단 {idx}번 10/1 이후 {len(rows)}줄")
                for k, v in sorted(c.items()):
                    print(" ", v, "상태", k[0], k[1], "거래처코드", "있음" if k[2] else "없음", "품명", k[3], "카드사코드", "있음" if k[4] else "없음")
            finally:
                sc.close()
        finally:
            sa.close()

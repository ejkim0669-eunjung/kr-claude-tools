# -*- coding: utf-8 -*-
"""조사용(읽기만): 명단 N번 — 카드 화면 since 이후 중복전표(4) 줄과, 같은 날·같은 금액의 매입매출전표 유형17 수 / 백업(지운 전표) 수 비교."""
import os, sys, json, glob, collections
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
sys.stdout.reconfigure(encoding="utf-8")
import wehago_card_sales_axtax as M
from playwright.sync_api import sync_playwright
n = int(sys.argv[1]); (idx, name, biz), = M.targets({n})
M.A.CC_STATES = set(M.A.CC_STATES) | {"삭제"}
bk = [json.load(open(f, encoding="utf-8")) for f in glob.glob(os.path.join(M.BACKUP, f"{n}_2026*.json"))]
with sync_playwright() as p:
    ctx = p.chromium.connect_over_cdp(M.A.CDP).contexts[0]
    main = [x for x in ctx.pages if x.url.startswith("https://www.wehago.com/#/main")][0]
    sa = M.A.open_smarta(ctx, main, biz, name)
    sc, _ = M.open_sales(ctx, sa)
    M.prepare(sc, "1001")
    rows = M.read(sc)
    dup = [r for r in rows if r["st"] == "4" and r["da"] >= "20261001"]
    M.open_sabk(sa); M.S.YEAR = 2026
    sab = {}
    for r in dup:
        m = int(r["da"][4:6])
        if m not in sab: sab[m] = M.sabk_month(sa, m)[0]
        same_card = [x for x in rows if x["da"] == r["da"] and int(x["total"]) == int(r["total"])]
        now = [x for x in sab[m] if str(x["da_date"]) == r["da"] and int(x["mn_sum"]) == int(r["total"])]
        old = [x for x in bk if str(x["da_date"]) == r["da"] and int(x["mn_sum"]) == int(r["total"])]
        print(r["key"], "카드 같은날·금액 줄", [(x["key"], x["st"]) for x in same_card], "| 지금 전표", [(x["no_acct"], x["ty_mth2"], x["cd_trade"], x["nm_good"]) for x in now], "| 지운 전표", len(old), "금액자릿수", len(str(int(r["total"]))))
    sc.close(); sa.close()

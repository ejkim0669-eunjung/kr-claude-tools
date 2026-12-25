# -*- coding: utf-8 -*-
"""조사용(읽기만): 명단 N번 회사 매입매출전표(SABK0103) 한 달 조회 → 카드매출(유형 17 카과 등) 줄의 키 칸 보기."""
import os, sys, json
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
sys.stdout.reconfigure(encoding="utf-8")
import ilove_slip_axtax as S, wehago_card_sales_axtax as M
from playwright.sync_api import sync_playwright
(idx, name, biz), = M.targets({int(sys.argv[1])})
S.FIRM = name; S.YEAR = 2026
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(S.CDP if hasattr(S, "CDP") else "http://127.0.0.1:9333").contexts[0]
    sa, new = S.open_screen(c)
    for m in map(int, sys.argv[2:]):
        if m == int(sys.argv[2]): sa.get_by_text("기간", exact=True).first.click(); sa.wait_for_timeout(1500)
        rows, last = S.query(sa, m)
        print(m, "월 줄", len(rows))
        for r in rows:
            if r.get("sq_sbguid") or "카" in str(r.get("nm_mth2", "")) or str(r.get("ty_mth2")) in ("17",):
                print({k: v for k, v in r.items() if k in ("da_date", "no_acct", "ty_mth2", "nm_good", "cd_trade", "nm_trade", "sq_sbguid", "cd_ctrade", "nm_ctrade", "ty_bungae", "sq_sbook")})
        if m == int(sys.argv[2]) and rows: print("칸:", sorted(rows[0].keys()))

# -*- coding: utf-8 -*-
"""조사용(읽기만): 지운 전표 저장본(카드매출재전송\\N_날짜_번호.json)과 지금 매입매출전표 그날 유형17 줄 비교."""
import os, sys, json, glob
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
sys.stdout.reconfigure(encoding="utf-8")
import ilove_slip_axtax as S, wehago_card_sales_axtax as M
from playwright.sync_api import sync_playwright
n = int(sys.argv[1]); (idx, name, biz), = M.targets({n})
S.FIRM = name; S.YEAR = 2026
OUT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "카드매출재전송")
SAME = ("da_date", "ty_mth", "ty_mth2", "mn_sum", "mn_vat", "mn_mnam", "nm_good", "ty_bungae", "no_cash")
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp("http://127.0.0.1:9333").contexts[0]
    sa, _ = S.open_screen(c)
    if sa.locator(".fake_inputbox:visible").count() < 2:
        sa.get_by_text("기간", exact=True).first.click(); sa.wait_for_timeout(1500)
    cache = {}
    for f in sorted(glob.glob(os.path.join(OUT, f"{n}_*.json"))):
        old = json.load(open(f, encoding="utf-8")); m = int(old["da_date"][4:6])
        if m not in cache: cache[m] = S.query(sa, m)[0]
        now = [r for r in cache[m] if r["da_date"] == old["da_date"] and r["ty_mth2"] == 17 and all(r.get(k) == old.get(k) for k in SAME)]
        print(os.path.basename(f), "같은 줄", len(now), [(r["cd_trade"], r["cd_ctrade"], r["nm_trade"], r["nm_good"], r.get("dt_modify")) for r in now])
    sa.close()

# -*- coding: utf-8 -*-
"""매입매출전표(SABK0103) 전표들의 아래 분개 줄 읽기 (2026-12-19, ★읽기만). 인자: 월:일자:전표번호 …
  python -I read_bungae.py 9:20260930:50007 8:20260831:50001"""
import sys
sys.path.insert(0, r"C:\hometax-axtax")
from playwright.sync_api import sync_playwright
import ilove_slip_axtax as L

TOP, LOW = (320, 265), (800, 569)
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(L.CDP).contexts[0]
    sa, _ = L.open_screen(c); sa.bring_to_front()
    cache = {}
    for a in sys.argv[1:]:
        m, dt, no = a.split(":"); m = int(m)
        rows = cache.get(m) or cache.setdefault(m, L.query(sa, m)[0])
        i = [k for k, r in enumerate(rows) if str(r.get("da_date")) == dt and str(int(r.get("no_acct"))) == no]
        if len(i) != 1:
            print(a, "위 표 줄", len(i), "— 건너뜀"); continue
        sa.mouse.click(*TOP); sa.wait_for_timeout(1000)
        sa.evaluate(f"() => {{ const g = Grids.getActiveGrid(); g.setFocus(); g.setCurrent({{dataRow: {i[0]}, column: 'nm_trade'}}); }}"); sa.wait_for_timeout(2500)
        sa.mouse.click(*LOW); sa.wait_for_timeout(1500)
        low = [r for r in sa.evaluate("() => Grids.getActiveGrid().getDataProvider().getJsonRows(0, -1)") if r.get("no_acct")]
        ok = all(str(r.get("no_acct")) == no and str(r.get("da_date")) == dt for r in low)
        print(a, rows[i[0]].get("nm_trade"), "|", rows[i[0]].get("nm_good"), "|", "확인" if ok else "★다른 전표",
              "|", ", ".join(f"{'차' if r['ty_gubn'] == '3' else '대'} {r['cd_acctit']} {r['nm_acctit']}" for r in low))
        sa.mouse.click(*TOP); sa.wait_for_timeout(800)

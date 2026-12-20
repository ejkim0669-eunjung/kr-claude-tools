# -*- coding: utf-8 -*-
"""읽기만: 아이러브아트센터 매입매출전표 분개 줄 (read_bungae.py 방식). 인자 월:일자:전표번호 … [--y 2025]"""
import sys, os, json
HERE = os.path.dirname(os.path.abspath(__file__)); sys.path.insert(0, os.path.dirname(os.path.dirname(HERE))); sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
import ilove_slip_axtax as L
L.FIRM = "아이러브아트센터"
TOP, LOW = (320, 265), (800, 569)
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(L.CDP).contexts[0]
    sa, _ = L.open_screen(c); sa.bring_to_front()
    sa.locator("button:visible", has_text="기간").first.click(); sa.wait_for_timeout(1500)
    cache = {}
    for a in sys.argv[1:]:
        m, dt, no = a.split(":"); m = int(m)
        rows = cache.get(m) or cache.setdefault(m, L.query(sa, m)[0])
        i = [k for k, r in enumerate(rows) if str(r.get("da_date")) == dt and str(int(r.get("no_acct"))) == no]
        if len(i) != 1: print(a, "줄", len(i)); continue
        sa.mouse.click(*TOP); sa.wait_for_timeout(1000)
        sa.evaluate(f"() => {{ const g = Grids.getActiveGrid(); g.setFocus(); g.setCurrent({{dataRow: {i[0]}, column: 'nm_trade'}}); }}"); sa.wait_for_timeout(2500)
        sa.mouse.click(*LOW); sa.wait_for_timeout(1500)
        low = [r for r in sa.evaluate("() => Grids.getActiveGrid().getDataProvider().getJsonRows(0, -1)") if r.get("no_acct")]
        print(a, "|", "; ".join(f"{r['ty_gubn']} {r['cd_acctit']} {r.get('nm_acctit')} {str(r.get('cd_trade') or '').strip()} {r.get('nm_trade')} {r.get('mn_bungae1') or r.get('mn_bungae2')} {r.get('nm_remark')}" for r in low))
        sa.mouse.click(*TOP); sa.wait_for_timeout(800)
    sa.close()

# -*- coding: utf-8 -*-
"""읽기만: 아이러브아트센터 2025 기수로 바꿔 매입매출 한전 전표 분개 보기(1·7월), 끝나면 2026 되돌림"""
import sys, os, re
HERE = os.path.dirname(os.path.abspath(__file__)); sys.path.insert(0, os.path.dirname(os.path.dirname(HERE))); sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
import ilove_slip_axtax as L, wehago_research_salary_axtax as w, wehago_invest_check_axtax as inv
L.FIRM = "아이러브아트센터"; L.YEAR = 2025
TOP, LOW = (320, 265), (800, 569)
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(L.CDP).contexts[0]
    sa, _ = L.open_screen(c); w.firm_tab = lambda c, kind: (sa, False)
    try:
        inv.set_year(c, 2025)
        sa.evaluate("() => { location.hash = location.hash.replace(/SA[A-Z]{2}\\d{4}|account(?=\\?)/, m => m.startsWith('SA') ? 'SABK0103' : 'account/SABK0103'); }"); sa.wait_for_timeout(6000)
        if "SABK0103" not in sa.url or "2025.01.01" not in inv.hdr(sa): raise SystemExit(f"화면/기수 다름 {sa.url} {inv.hdr(sa)}")
        L.cancel_cfg(sa)
        sa.locator("button:visible", has_text="기간").first.click(); sa.wait_for_timeout(1500)
        for m in (1, 7):
            rows, _ = L.query(sa, m)
            i = [k for k, r in enumerate(rows) if r.get("nm_trade") == "한국전력공사"]
            print(m, "월 한전 줄", len(i))
            for k in i:
                sa.mouse.click(*TOP); sa.wait_for_timeout(1000)
                sa.evaluate(f"() => {{ const g = Grids.getActiveGrid(); g.setFocus(); g.setCurrent({{dataRow: {k}, column: 'nm_trade'}}); }}"); sa.wait_for_timeout(2500)
                sa.mouse.click(*LOW); sa.wait_for_timeout(1500)
                low = [r for r in sa.evaluate("() => Grids.getActiveGrid().getDataProvider().getJsonRows(0, -1)") if r.get("no_acct")]
                print(rows[k].get("da_date"), "|", "; ".join(f"{r['ty_gubn']} {r['cd_acctit']} {r.get('nm_acctit')} {str(r.get('cd_trade') or '').strip()} {r.get('nm_trade')} {r.get('mn_bungae1') or r.get('mn_bungae2')} {r.get('nm_remark')}" for r in low))
                sa.mouse.click(*TOP); sa.wait_for_timeout(800)
    finally:
        inv.set_year(c, 2026); print("기수:", inv.hdr(sa)); sa.close()

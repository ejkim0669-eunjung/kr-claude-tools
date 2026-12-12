# -*- coding: utf-8 -*-
"""읽기만: 에이블투앤티포 일반전표 1/1~오늘에서 적요 '보증금' 줄 + 그 전표 전체 줄."""
import sys, os, json, datetime
sys.path.insert(0, r"C:\hometax-axtax")
import wehago_research_salary_axtax as w
sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
w.FIRM = "에이블투앤티포"
T = datetime.date.today()
amt = lambda r: int(r.get("mn_bungae1") or 0) + int(r.get("mn_bungae2") or 0)
with sync_playwright() as pw:
    c = pw.chromium.connect_over_cdp(w.CDP).contexts[0]
    sa = w.open_slip(c)
    G = w.show_period(sa, "0101", f"{T:%m%d}")
    print("일반전표", len(G), "줄"); json.dump(G, open("gl.json","w",encoding="utf-8"), ensure_ascii=False)
    import sys as _s; _s.exit(0)
    keys = {(g.get("da_date"), str(g.get("no_acct"))) for g in G if "보증금" in str(g.get("nm_remark") or "")}
    for i, g in enumerate(G):
        if (g.get("da_date"), str(g.get("no_acct"))) in keys:
            print(i, g.get("da_date"), g.get("no_acct"), "구분", g.get("ty_gubn"), g.get("cd_acctit"), g.get("nm_acctit"), "거래처", g.get("cd_trade"), g.get("nm_trade"), "금액자리", len(str(amt(g))), "20만" if amt(g)==200000 else "", "|", g.get("nm_remark"))

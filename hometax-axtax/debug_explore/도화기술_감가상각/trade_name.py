# -*- coding: utf-8 -*-
"""★쓰기: 도화기술 12/31 감가상각 10줄 거래처 칸(nm_trade)에 자산명(코드 없이, 2025-12-31 전표와 같은 방식). 첫 줄 넣고 재조회 확인 뒤 나머지."""
import sys, json, os
sys.path.insert(0, r"C:\hometax-axtax")
import wehago_research_salary_axtax as W
from playwright.sync_api import sync_playwright
W.FIRM = "도화기술"
NAME = {"1": "특허권", "2": "셀토스 328러 1602 5인승 중형승용차", "3": "비품", "4": "소프트웨어", "5": "소프트웨어"}
ACC = [("1", "84000"), ("1", "23200"), ("2", "81800"), ("2", "20900"), ("3", "21300"), ("3", "81800"), ("4", "81800"), ("4", "22200"), ("5", "81800"), ("5", "22300")]
s = lambda v: str(v or "").strip()
rest = lambda G: [(r["da_date"], r["no_acct"], s(r["ty_gubn"]), r["cd_acctit"], s(r["cd_trade"]), s(r["mn_bungae1"]), s(r["mn_bungae2"]), s(r["nm_remark"])) for r in G]
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(W.CDP).contexts[0]; sa = W.open_slip(c)
    sa.evaluate("() => Grids.getActiveGrid().cancel()")
    show = lambda: [r for r in W.show_period(sa, "1231", "1231") if r["da_date"]]
    G = show(); base = rest(G)
    if [(r["no_acct"], r["cd_acctit"]) for r in G] != ACC: sys.exit("12/31 줄이 예상과 다름 — 멈춤")
    json.dump(G, open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "수정전_1231.json"), "w", encoding="utf-8"), ensure_ascii=False)
    for part in (range(1), range(1, 10)):
        for i in part:
            want = NAME[ACC[i][0]]
            if s(G[i]["nm_trade"]) == want: continue
            try: W.edit(sa, i, "nm_trade", s(G[i]["nm_trade"]), want)
            except W.Stop as e: sys.exit(f"{i}번 줄: {e}")
        G = show()
        bad = [i for i in range(part.stop) if s(G[i]["nm_trade"]) != NAME[ACC[i][0]]]
        print("재조회: 넣은 줄 중 다름", bad, "· 다른 칸 그대로", rest(G) == base)
        if bad or rest(G) != base: sys.exit("멈춤 — 사람 확인")
    for r in G: print(r["no_acct"], r["cd_acctit"], r["nm_acctit"], "|", s(r["cd_trade"]), r["nm_trade"], "|", s(r["nm_remark"]))

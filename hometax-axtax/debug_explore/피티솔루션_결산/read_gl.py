# -*- coding: utf-8 -*-
"""읽기만: 피티솔루션 일반전표 0101~1231 → gl_2026.json, 상각 전표·월별 손익 계정."""
import os, sys, json, collections
HERE = os.path.dirname(os.path.abspath(__file__)); sys.path.insert(0, os.path.dirname(os.path.dirname(HERE))); sys.stdout.reconfigure(encoding="utf-8")
import wehago_research_salary_axtax as W
from playwright.sync_api import sync_playwright
W.FIRM = "피티솔루션"
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(W.CDP).contexts[0]; old = set(c.pages)
    sa = W.open_slip(c); rows = W.show_period(sa, "0101", "1231")
    if sa not in old: sa.close()
json.dump(rows, open(os.path.join(HERE, "gl_2026.json"), "w", encoding="utf-8"), ensure_ascii=False)
n = lambda v: int(float(v or 0)); print(len(rows), "줄")
ks = {(r["da_date"], r["no_acct"]) for r in rows if "상각" in (r["nm_remark"] or "") + (r["nm_acctit"] or "")}
for r in rows:
    if (r["da_date"], r["no_acct"]) in ks: print(r["da_date"], r["no_acct"], r["cd_acctit"], r["nm_acctit"], n(r["mn_bungae1"]), n(r["mn_bungae2"]), r["nm_trade"], r["nm_remark"])
t = collections.defaultdict(lambda: [0] * 13)
for r in rows:
    a = str(r["cd_acctit"])
    if a[:1] in "456789" and r["month"]: t[a + " " + (r["nm_acctit"] or "")][r["month"]] += n(r["mn_bungae1"]) - n(r["mn_bungae2"])
for k in sorted(t): print(k, [round(x / 1000) for x in t[k][1:]])

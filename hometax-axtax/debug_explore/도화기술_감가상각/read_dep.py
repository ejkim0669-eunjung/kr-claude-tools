# -*- coding: utf-8 -*-
"""조사용(읽기만): 도화기술 일반전표 0101~1231 → json, 감가상각 관련 전표 보기(금액은 자릿수만)."""
import os, sys, json
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.dirname(os.path.dirname(HERE)))
import wehago_research_salary_axtax as W
from playwright.sync_api import sync_playwright
W.FIRM = "도화기술"
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(W.CDP).contexts[0]
    sa = W.open_slip(c)
    print(sa.title(), sa.url[:200])
    rows = W.show_period(sa, "0101", "1231")
json.dump(rows, open(os.path.join(HERE, "gl_2026.json"), "w", encoding="utf-8"), ensure_ascii=False)
n = lambda v: int(float(v or 0))
print(len(rows), "줄, 마지막 날짜", max(str(r["da_date"]) for r in rows))
A = {"81800", "84000", "20900", "21300", "22200", "22300", "23200"}
ks = {(r["da_date"], r["no_acct"]) for r in rows if r["cd_acctit"] in A or "상각" in (r["nm_remark"] or "")}
for k in sorted(ks):
    g = [r for r in rows if (r["da_date"], r["no_acct"]) == k]
    print(k, len(g), "줄 차대차이", sum(n(r["mn_bungae1"]) - n(r["mn_bungae2"]) for r in g))
    for r in g:
        a, b = n(r["mn_bungae1"]), n(r["mn_bungae2"])
        print("  ", r["ty_gubn"], r["cd_acctit"], r["nm_acctit"], "차" if a else "대", len(str(abs(a or b))), "자리", r["cd_trade"], (r["nm_remark"] or "").strip(), r["dt_modify"])
print("12/31 줄 수", sum(str(r["da_date"]) == "20261231" for r in rows))

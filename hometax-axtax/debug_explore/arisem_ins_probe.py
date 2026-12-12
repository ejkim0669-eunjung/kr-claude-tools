# -*- coding: utf-8 -*-
"""아리씨엠 4대보험 납부 전표 모양 보기(읽기만) — ins_plan 이 '납부 전표 없음' 이라 읽기가 맞는지 증명.
사용: python -I debug_explore\arisem_ins_probe.py 0901 1131   (기간 MMDD 두 개)"""
import sys, re, datetime
sys.path.insert(0, r"C:\hometax-axtax")
import wehago_research_salary_axtax as rs
from playwright.sync_api import sync_playwright

a_md, b_md = sys.argv[1], sys.argv[2]
rs.FIRM = "아리씨엠"
OUT = rf"C:\hometax-axtax\debug_explore\연구원현황\아리씨엠_보험전표_{a_md}-{b_md}.txt"
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(rs.CDP).contexts[0]
    sa = rs.open_slip(c); sa.bring_to_front()
    rows = rs.show_period(sa, a_md, b_md)
key = lambda r: (str(r["da_date"]), str(r["no_acct"]))
hit = {key(r) for r in rows if re.search(r"보험|연금|사회보험|4대", str(r.get("nm_remark")) + str(r.get("nm_acctit")))}
with open(OUT, "w", encoding="utf-8") as f:
    for k in sorted(hit):
        f.write(f"== {k[0]} 전표{k[1]}\n")
        for r in [x for x in rows if key(x) == k]:
            f.write(f"  {r['cd_acctit']} {r.get('nm_acctit')} 차{r.get('mn_bungae1')} 대{r.get('mn_bungae2')} 적요={r.get('nm_remark')} 거래처={r.get('nm_trade')}\n")
print(f"보험 관련 전표 {len(hit)}개 → {OUT}")
for k in sorted(hit):
    ls = [x for x in rows if key(x) == k]
    print(k[0], f"전표{k[1]}", " | ".join(f"{r['cd_acctit']} {r.get('nm_acctit')} {len(str(int(float(r.get('mn_bungae1') or 0) or float(r.get('mn_bungae2') or 0))))}자리 적요:{str(r.get('nm_remark'))[:14]}" for r in ls))

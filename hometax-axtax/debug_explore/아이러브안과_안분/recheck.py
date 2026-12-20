# -*- coding: utf-8 -*-
"""읽기만: 2026 일반전표 다시 읽어 plan_2026.json 과 대조(이자 나눔 11·전력비 11·수도료 3)."""
import sys, os, json
HERE = os.path.dirname(os.path.abspath(__file__)); sys.path.insert(0, os.path.dirname(os.path.dirname(HERE))); sys.stdout.reconfigure(encoding="utf-8")
import wehago_research_salary_axtax as W
from playwright.sync_api import sync_playwright
W.FIRM = "아이러브안과의원"
p = json.load(open(os.path.join(HERE, "plan_2026.json"), encoding="utf-8"))
amt = lambda x: int(x["mn_bungae1"] or 0) + int(x["mn_bungae2"] or 0)
with sync_playwright() as pw:
    c = pw.chromium.connect_over_cdp(W.CDP).contexts[0]
    sa = W.open_slip(c); rows = W.show_period(sa, "0101", "1231")
bad = []
for i in p["interest"]:
    s = sorted((x["cd_acctit"], str(x["cd_trade"] or "").strip(), amt(x)) for x in rows if str(x["da_date"]) == str(i["date"]) and str(x["no_acct"]) == str(i["no"]) and str(x["ty_gubn"]) == "3")
    if s != sorted([("93100", "0000098100", i["ilove"]), ("33800", "0000000449", i["art"]), ("33800", "", i["own"])]): bad.append(("이자", i["m"]))
for k, acct, rem in (("elec", "81600", "한국전력공사"), ("water", "81500", "수도료")):
    for e in p[k]:
        s = [x for x in rows if str(x["da_date"]) == str(e["date"]) and x["cd_acctit"] == acct and x["nm_remark"] == rem]
        if len(s) != 1 or amt(s[0]) != e["ilove"]: bad.append((k, e["m"], len(s)))
tot = lambda a: sum(amt(x) for x in rows if x["cd_acctit"] == a and str(x["ty_gubn"]) == "3")
print("다른 곳:", bad or "없음")
print("이자비용 93100 32-00032 합 = 계획 안과 몫 합:", sum(amt(x) for x in rows if x["cd_acctit"] == "93100" and "32-00032" in (x["nm_remark"] or "")) == sum(i["ilove"] for i in p["interest"]))

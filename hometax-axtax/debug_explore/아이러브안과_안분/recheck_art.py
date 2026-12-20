# -*- coding: utf-8 -*-
"""읽기만: 아이러브아트센터 2026 일반전표 다시 읽어 plan_2026.json 과 대조(이자 11·전기 안과분 11·수도 나눔 3)."""
import sys, os, json
HERE = os.path.dirname(os.path.abspath(__file__)); sys.path.insert(0, os.path.dirname(os.path.dirname(HERE))); sys.stdout.reconfigure(encoding="utf-8")
import wehago_research_salary_axtax as W, ilove_slip_axtax as L
from playwright.sync_api import sync_playwright
W.FIRM = L.FIRM = "아이러브아트센터"
p = json.load(open(os.path.join(HERE, "plan_2026.json"), encoding="utf-8"))
amt = lambda x: int(x["mn_bungae1"] or 0) + int(x["mn_bungae2"] or 0)
with sync_playwright() as pw:
    c = pw.chromium.connect_over_cdp(W.CDP).contexts[0]
    tabs = [x for x in c.pages if "smarta.wehago.com/#/smarta/account" in x.url and W.FIRM in x.locator("body").inner_text()[:3000]]
    sa0 = tabs[0] if tabs else L.open_screen(c)[0]
    W.firm_tab = lambda c, kind: (sa0, False)
    rows = W.show_period(W.open_slip(c), "0101", "1231")
    for t in tabs[1:] + [sa0]: t.close()   # SmartA 탭 쌓임 방지
D = lambda d, a, g: [x for x in rows if str(x["da_date"]) == str(d) and x["cd_acctit"] == a and str(x["ty_gubn"]) == g]
bad = []
for i in p["interest"]:
    if [amt(x) for x in D(i["date"], "93100", "3")] != [i["art"]]: bad.append(("이자", i["m"]))
for e in p["elec"]:
    if [amt(x) for x in D(e["date"], "33800", "3") if x["nm_remark"] == "전기요금 안과분"] != [e["ilove"]]: bad.append(("전기", e["m"]))
for w in p["water"]:
    if sorted(amt(x) for x in D(w["date"], "81500", "3") + D(w["date"], "33800", "3")) != sorted([w["total"] - w["ilove"], w["ilove"]]): bad.append(("수도", w["m"]))
print("다른 곳:", bad or "없음")

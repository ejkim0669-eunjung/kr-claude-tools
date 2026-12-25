# -*- coding: utf-8 -*-
"""조사용(읽기만): 도화기술 고정자산관리대장 → fa_2026.json, 9/30 감가상각 전표 금액과 비율 비교(금액은 자릿수만)."""
import os, sys, json
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.dirname(os.path.dirname(HERE)))
import wehago_research_salary_axtax as W
from playwright.sync_api import sync_playwright
W.FIRM = "도화기술"
n = lambda v: int(float(str(v or 0).replace(",", "")))
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(W.CDP).contexts[0]
    sa, _ = W.firm_tab(c, "account")
    if "SAAS0107" not in sa.url:
        sa.evaluate("() => { location.hash = location.hash.replace(/[A-Z]{4}\\d{4}/, 'SAAS0107'); }")
        sa.wait_for_url("**/SAAS0107**", timeout=20000); sa.wait_for_timeout(5000)
    with sa.expect_response(lambda r: "saas0107/allfixlist" in r.url, timeout=20000) as ri:
        sa.get_by_role("button", name="조회", exact=True).locator("visible=true").last.click()
    print(ri.value.status, ri.value.url.split("?")[1][:120])
    sa.wait_for_timeout(2500)
    fa = sa.evaluate("()=>Grids.getActiveGrid().getDataProvider().getJsonRows(0,-1)")
    cols = sa.evaluate("()=>Grids.getActiveGrid().getColumns().map(c=>[c.fieldName||c.name,(c.header&&c.header.text)||''])")
json.dump({"rows": fa, "cols": cols}, open(os.path.join(HERE, "fa_2026.json"), "w", encoding="utf-8"), ensure_ascii=False)
print(cols)
for r in fa:
    print(r.get("cd_acctit"), r.get("nm_acctit"), "|", r.get("nm_fixast"), r.get("da_acquire"), "월수", r.get("cnt_conts"), "회사계상", len(str(n(r.get("mn_codepre")))), "자리, 범위액과 같음", n(r.get("mn_codepre")) == n(r.get("mn_ctdepre1")), "처분", r.get("da_trananddisuse"))
gl = [r for r in json.load(open(os.path.join(HERE, "gl_2026.json"), encoding="utf-8")) if str(r["da_date"]) == "20260930" and r["no_acct"] == "9"]
print("--- 전표금액 ÷ 대장 연 상각비 (0.75 = 9개월, 1 = 1년)")
for g in gl:
    a = n(g["mn_bungae1"]) or n(g["mn_bungae2"])
    m = [(r.get("nm_acctit"), r.get("nm_fixast") or "계", round(a / n(r["mn_codepre"]), 5)) for r in fa if n(r.get("mn_codepre")) and 0.05 < a / n(r["mn_codepre"]) < 1.5]
    print(g["ty_gubn"], g["cd_acctit"], g["nm_acctit"], m)

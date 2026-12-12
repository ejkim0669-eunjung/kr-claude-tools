# -*- coding: utf-8 -*-
"""plan10.json 의 '넣기' 줄만 거래처코드 입력 → 하루치 재조회로 확인 (화면지도 33 edit 방식)"""
import sys, json, re, time
sys.path.insert(0, r"C:\hometax-axtax")
import wehago_research_salary_axtax as W
from playwright.sync_api import sync_playwright
W.FIRM = "트레이드콤"
key = lambda s: re.sub(r"\s", "", str(s or "")).upper()
PLAN = sys.argv[1] if len(sys.argv) > 1 else "plan10.json"
todo = [p for p in json.load(open(PLAN, encoding="utf-8")) if p["상태"] == "넣기"]
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(W.CDP).contexts[0]
    sa = W.open_slip(c); sa.bring_to_front()
    for t in todo:
        md = str(t["date"])[4:]
        rows = W.show_period(sa, md, md)
        hit = [i for i, r in enumerate(rows) if r.get("no_acct") == t["no"] and str(r.get("cd_acctit", "")).startswith(t.get("acct", "108"))
               and key(r.get("nm_remark")) == key(t["remark"]) and not (r.get("cd_trade") or "").strip()]
        if len(hit) != 1:
            print("멈춤 — 맞는 줄", len(hit), "개", t["date"], t["no"]); sys.exit(1)
        code = t["후보"][0][0]
        W.edit(sa, hit[0], "cd_trade", "", code)
        time.sleep(2)
        rows = W.show_period(sa, md, md)
        ok = [r for r in rows if r.get("no_acct") == t["no"] and key(r.get("nm_remark")) == key(t["remark"]) and str(r.get("cd_acctit", "")).startswith(t.get("acct", "108"))]
        print(t["date"], t["no"], "재조회 거래처", [r.get("cd_trade") for r in ok], "기대", code, "→", "확인" if [r.get("cd_trade") for r in ok] == [code] else "다름")
        time.sleep(3)

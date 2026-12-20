# -*- coding: utf-8 -*-
"""★쓰기: 아이러브아트센터 2026 수도 출금 전표(수도26MM일반) 나눔 — 2025 와 같이 81500 = 아트센터 몫, 차 33800 인출금 아이러브안과의원(0000000126) = 안과 몫.
python -I art_water_fix.py [--apply]  (interest_fix.py 방식: 81500 줄 자리에 Insert → 81500 줄임 → 재조회, 이미 나뉘었으면 건너뜀)"""
import sys, os, json, argparse
HERE = os.path.dirname(os.path.abspath(__file__)); sys.path.insert(0, os.path.dirname(os.path.dirname(HERE))); sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
import wehago_research_salary_axtax as W, ilove_slip_axtax as L
W.FIRM = "아이러브아트센터"; ANG = "0000000126"
ap = argparse.ArgumentParser(); ap.add_argument("--apply", action="store_true"); a = ap.parse_args()
jobs = json.load(open(os.path.join(HERE, "plan_2026.json"), encoding="utf-8"))["water"]
amt = lambda r: int(str(r.get("mn_bungae1") or r.get("mn_bungae2") or 0).replace(",", "") or 0)
grid = lambda sa: sa.evaluate("() => Grids.getActiveGrid().getDataProvider().getJsonRows(0, -1)")
tr = lambda r: str(r.get("cd_trade") or "").strip()
def put(sa, i, col, val):
    cur = str(sa.evaluate(f"() => Grids.getActiveGrid().getDataProvider().getJsonRow({i})").get(col) or "").replace(",", "").strip()
    if cur != str(val): W.edit(sa, i, col, "" if cur in ("0", "None") else cur, val)
def slip(sa, j):
    g = grid(sa); return g, [i for i, r in enumerate(g) if str(r.get("da_date")) == str(j["date"]) and str(r.get("no_acct")) == "1"]
def shape(sa, j):
    md = str(j["date"])[4:]; rows = W.show_period(sa, md, md)
    s = [r for r in rows if str(r.get("no_acct")) == "1"]
    return sorted((r["cd_acctit"], tr(r), amt(r)) for r in s if str(r["ty_gubn"]) == "3"), sum(amt(r) for r in s if str(r["ty_gubn"]) == "4")
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(W.CDP).contexts[0]
    tabs = [x for x in c.pages if "smarta.wehago.com/#/smarta/account" in x.url and W.FIRM in x.locator("body").inner_text()[:3000]]
    if len(tabs) == 1: sa0 = tabs[0]
    else: L.FIRM = W.FIRM; sa0, _ = L.open_screen(c)
    W.firm_tab = lambda c, kind: (sa0, False)
    sa = W.open_slip(c); sa.bring_to_front()
    for j in jobs:
        want = sorted([("81500", "", j["total"] - j["ilove"]), ("33800", ANG, j["ilove"])])
        dr, cr = shape(sa, j)
        if dr == want and cr == j["total"]: print(j["date"], "이미 나뉨"); continue
        if dr != [("81500", "", j["total"])] or cr != j["total"]: raise W.Stop(f"{j['date']} 전표 모양 다름 {[(x[0], x[1]) for x in dr]}")
        print(j["date"], "33800 넣고 81500 줄임", flush=True)
        if not a.apply: continue
        g, idx = slip(sa, j); y = [i for i in idx if g[i]["cd_acctit"] == "81500"]; at = y[0]; rem = g[at].get("nm_remark") or ""
        sa.evaluate(f"() => {{ const g = Grids.getActiveGrid(); g.setCurrent({{dataRow: {at}, column: 'cd_acctit'}}); g.setFocus(); }}"); sa.wait_for_timeout(800)
        sa.keyboard.press("Insert"); sa.wait_for_timeout(1500)
        g = grid(sa); new = [i for i, r in enumerate(g) if r.get("lineInsert") == "1"]
        if new != [at] or str(g[at].get("no_acct")) != "1": raise W.Stop(f"새 줄 위치 {new} — {at} 아님")
        for col, v in (("ty_gubn", "3"), ("cd_acctit", "33800"), ("cd_trade", ANG), ("mn_bungae1", j["ilove"]), ("nm_remark", rem)): put(sa, at, col, v)
        g, idx = slip(sa, j); y = [i for i in idx if g[i]["cd_acctit"] == "81500"]
        W.edit(sa, y[0], "mn_bungae1", amt(g[y[0]]), j["total"] - j["ilove"]); sa.wait_for_timeout(1500)
        dr, cr = shape(sa, j); ok = dr == want and cr == j["total"]
        print("  재조회", "같음" if ok else "다름", flush=True)
        if not ok: raise W.Stop("재조회 다름 — 멈춤")
    if len(tabs) != 1: sa0.close()
print("끝")

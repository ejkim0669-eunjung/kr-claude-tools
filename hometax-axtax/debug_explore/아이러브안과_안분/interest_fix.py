# -*- coding: utf-8 -*-
"""★쓰기: 아이러브안과의원 2026 이자(32-00032) 전표 나눔 — plan_2026.json 대로 (2026-12-19 사용자 '실제 수정').
전표마다: 대변 줄 자리에 Insert 로 33800 인출금(아트센터 0000000449) · 33800 인출금(거래처 없음) 줄 → 93100 금액을 안과 몫으로 줄임 → 재조회 대조.
다시 돌리면 이미 나뉜 전표는 건너뜀. python -I interest_fix.py [--only 1] [--apply]  (방식 = 아이러브안과_4대보험예수금\fix.py)"""
import sys, os, json, argparse
HERE = os.path.dirname(os.path.abspath(__file__)); sys.path.insert(0, os.path.dirname(os.path.dirname(HERE))); sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
import wehago_research_salary_axtax as W
W.FIRM = "아이러브안과의원"; ART = "0000000449"
ap = argparse.ArgumentParser(); ap.add_argument("--only", type=int); ap.add_argument("--apply", action="store_true"); a = ap.parse_args()
jobs = [j for j in json.load(open(os.path.join(HERE, "plan_2026.json"), encoding="utf-8"))["interest"] if a.only in (None, j["m"])]
amt = lambda r: int(str(r.get("mn_bungae1") or r.get("mn_bungae2") or 0).replace(",", "") or 0)
grid = lambda sa: sa.evaluate("() => Grids.getActiveGrid().getDataProvider().getJsonRows(0, -1)")
tr = lambda r: str(r.get("cd_trade") or "").strip()

def slip(sa, j):
    g = grid(sa); return g, [i for i, r in enumerate(g) if str(r.get("da_date")) == str(j["date"]) and str(r.get("no_acct")) == str(j["no"])]

def put(sa, i, col, val):
    cur = str(sa.evaluate(f"() => Grids.getActiveGrid().getDataProvider().getJsonRow({i})").get(col) or "").replace(",", "").strip()
    if cur == str(val): return
    W.edit(sa, i, col, "" if cur in ("0", "None") else cur, val)

def insert(sa, j, trade, val, remark):
    g, idx = slip(sa, j)
    y = [i for i in idx if g[i]["cd_acctit"] == "93100"]
    if len(y) != 1: raise W.Stop(f"93100 줄 {len(y)}개")
    at = y[0]   # 대변 줄이 전표 첫 줄이라 거기선 Insert 가 안 먹음(2026-12-19) → 93100 줄 자리에 넣음(93100 은 아래로 밀림)
    sa.evaluate(f"() => {{ const g = Grids.getActiveGrid(); g.setCurrent({{dataRow: {at}, column: 'cd_acctit'}}); g.setFocus(); }}"); sa.wait_for_timeout(800)
    before = {i for i, r in enumerate(g) if r.get("lineInsert") == "1"}   # 앞서 넣은 줄도 재조회 전까진 표시가 남음
    sa.keyboard.press("Insert"); sa.wait_for_timeout(1500)
    dl = [t.strip()[:60] for t in sa.locator(".WSC_LUXDialog:visible, .WSC_LUXDraggableDialog:visible").all_inner_texts()]
    if dl: raise W.Stop(f"Insert 뒤 창 {dl}")
    g = grid(sa); new = [i for i, r in enumerate(g) if r.get("lineInsert") == "1" and i not in {b if b < at else b + 1 for b in before}]
    if new != [at] or str(g[at].get("no_acct")) != str(j["no"]): raise W.Stop(f"새 줄 위치 {new} — {at} 아님")
    for col, v in (("ty_gubn", "3"), ("cd_acctit", "33800"), ("cd_trade", trade), ("mn_bungae1", val), ("nm_remark", remark)):
        if col == "cd_trade" and not v:   # 거래처 없음 줄 — 위하고가 앞 줄 거래처를 복사했으면 멈춤(지우는 방법 미확인)
            if tr(sa.evaluate(f"() => Grids.getActiveGrid().getDataProvider().getJsonRow({at})")): raise W.Stop("거래처 없음 줄에 거래처가 미리 채워짐 — 사람 확인")
            continue
        put(sa, at, col, v)

def shape(rows, j):
    s = [r for r in rows if str(r.get("no_acct")) == str(j["no"])]
    dr = sorted((r["cd_acctit"], tr(r), amt(r)) for r in s if str(r["ty_gubn"]) == "3")
    cr = sum(amt(r) for r in s if str(r["ty_gubn"]) == "4")
    return dr, cr

want = lambda j: sorted([("93100", "0000098100", j["ilove"]), ("33800", ART, j["art"]), ("33800", "", j["own"])])
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(W.CDP).contexts[0]
    tabs = [x for x in c.pages if "smarta.wehago.com/#/smarta/account" in x.url and W.FIRM in x.locator("body").inner_text()[:3000]]
    if not tabs: raise SystemExit("아이러브안과의원 회계 탭 없음")
    W.firm_tab = lambda c, kind: (tabs[0], False)
    sa = W.open_slip(c); sa.bring_to_front()
    for j in jobs:
        md = str(j["date"])[4:]
        rows = W.show_period(sa, md, md); dr, cr = shape(rows, j)
        if dr == want(j) and cr == j["total"]:
            print(f"{j['m']}월 {md}-{j['no']} 이미 나뉨 — 건너뜀", flush=True); continue
        have = [x for x in dr if x[0] == "33800"]
        if [x for x in dr if x[0] == "93100"] != [("93100", "0000098100", j["total"])] or cr != j["total"] or any(x not in want(j) for x in have):
            raise W.Stop(f"{j['m']}월 {md}-{j['no']} 전표 모양이 미리보기와 다름 {[(a_, b) for a_, b, _ in dr]}")
        print(f"{j['m']}월 {md}-{j['no']}: 33800 두 줄 넣고 93100 줄임", flush=True)
        if not a.apply: continue
        g, idx = slip(sa, j); rem = [g[i] for i in idx if g[i]["cd_acctit"] == "93100"][0].get("nm_remark") or ""
        if ("33800", ART, j["art"]) not in have: insert(sa, j, ART, j["art"], rem)
        if ("33800", "", j["own"]) not in have: insert(sa, j, "", j["own"], rem)
        g, idx = slip(sa, j); y = [i for i in idx if g[i]["cd_acctit"] == "93100"]
        if len(y) != 1: raise W.Stop("93100 줄 수 다름")
        W.edit(sa, y[0], "mn_bungae1", amt(g[y[0]]), j["ilove"])
        sa.wait_for_timeout(1500)
        rows = W.show_period(sa, md, md); dr, cr = shape(rows, j)
        ok = dr == want(j) and cr == j["total"] and sum(x[2] for x in dr) == cr
        print("  재조회", "같음" if ok else f"다름 {[(a_, b, len(str(v))) for a_, b, v in dr]}", flush=True)
        if not ok: raise W.Stop("재조회가 계획과 다름 — 멈춤")
print("끝")

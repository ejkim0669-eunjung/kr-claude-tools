# 아이러브안과 4대보험 납부 전표 나눔 — 예수금나눔_미리보기.xlsx 의 '나눔'·'계정만' 줄대로 (2026-12-16, 사용자 '실제 수정')
# python -I fix.py [--file 미리보기.xlsx] [--only 20260210:18] [--apply]   (--apply 없으면 할 일만 보임)
# 나눔: 원래 차변 25400 줄(전액) 다음에 Insert 로 비용·연체금·카드수수료 줄을 넣고, 마지막에 25400 금액을 근로자 몫으로 줄임.
#       다시 돌리면 이미 있는 줄(같은 계정·금액)은 건너뜀. 계정만: 산재 차변 25400 → 82100.
# 칸 쓰기는 W.edit(편집칸 값이 지금 값과 같을 때만, Esc 안 씀). 전표마다 재조회해 차변 합 = 대변 합 = 원래 금액 확인.
import sys, os, re, json, argparse
sys.path.insert(0, r"C:\hometax-axtax")
import openpyxl
from playwright.sync_api import sync_playwright
import wehago_research_salary_axtax as W
sys.stdout.reconfigure(encoding="utf-8")
W.FIRM = "아이러브안과의원"
HERE = os.path.dirname(os.path.abspath(__file__))
ap = argparse.ArgumentParser(); ap.add_argument("--only"); ap.add_argument("--apply", action="store_true"); ap.add_argument("--file", default="예수금나눔_미리보기.xlsx"); a = ap.parse_args()

jobs = []
for r in openpyxl.load_workbook(os.path.join(HERE, a.file)).active.iter_rows(min_row=2, values_only=True):
    if r[0] in ("나눔", "계정만"):
        jobs.append(dict(kind=r[0], date=str(r[1]), no=str(r[2]), card=int(r[5]), P=int(r[6] or 0), acct=(r[7] or "")[:5],
                         ex=int(r[8] or 0), L=int(r[9] or 0), fee=int(r[10] or 0)))
if a.only:
    jobs = [j for j in jobs if f"{j['date']}:{j['no']}" == a.only]
print("할 전표", len(jobs))

amt = lambda r: int(str(r.get("mn_bungae1") or r.get("mn_bungae2") or 0).replace(",", "") or 0)
grid = lambda sa: sa.evaluate("() => Grids.getActiveGrid().getDataProvider().getJsonRows(0, -1)")
def slip(sa, j):
    g = grid(sa); idx = [i for i, r in enumerate(g) if str(r.get("da_date")) == j["date"] and str(r.get("no_acct")) == j["no"]]
    return g, idx

def put(sa, i, col, val):
    cur = str(sa.evaluate(f"() => Grids.getActiveGrid().getDataProvider().getJsonRow({i})").get(col) or "").replace(",", "")
    if cur == str(val): return
    W.edit(sa, i, col, "" if cur in ("0", "None") else cur, val)   # 새 줄 빈 편집칸은 '' (화면지도 33)

def insert(sa, j, acct, trade, val, remark):
    g, idx = slip(sa, j)
    cr = [i for i in idx if str(g[i]["ty_gubn"]) == "4"]
    if len(cr) != 1: raise W.Stop(f"대변 줄 {len(cr)}개")
    at = cr[0]   # 대변 줄 자리에 넣음 → 차변 줄들 다음
    sa.evaluate(f"() => {{ const g = Grids.getActiveGrid(); g.setCurrent({{dataRow: {at}, column: 'cd_acctit'}}); g.setFocus(); }}"); sa.wait_for_timeout(800)
    sa.keyboard.press("Insert"); sa.wait_for_timeout(1500)
    dl = [t.strip()[:60] for t in sa.locator(".WSC_LUXDialog:visible, .WSC_LUXDraggableDialog:visible").all_inner_texts()]
    if dl: raise W.Stop(f"Insert 뒤 창 {dl}")
    g = grid(sa); new = [i for i, r in enumerate(g) if r.get("lineInsert") == "1"]
    if new != [at] or str(g[at].get("no_acct")) != j["no"]: raise W.Stop(f"새 줄 위치 {new} — {at} 아님")
    for col, v in (("ty_gubn", "3"), ("cd_acctit", acct), ("cd_trade", trade), ("mn_bungae1", val), ("nm_remark", remark)):
        put(sa, at, col, v)

def check(sa, j, want):
    sa.wait_for_timeout(1500)
    rows = W.show_period(sa, j["date"][4:], j["date"][4:])
    s = [r for r in rows if str(r.get("no_acct")) == j["no"]]
    dr = sorted((r["cd_acctit"], amt(r)) for r in s if str(r["ty_gubn"]) == "3")
    cr = sum(amt(r) for r in s if str(r["ty_gubn"]) == "4")
    ok = dr == sorted(want) and cr == j["card"] and sum(x[1] for x in dr) == cr
    print("  재조회", "같음" if ok else f"다름 — 차변 {[(c, len(str(v))) for c, v in dr]} 대변합 {'같음' if cr == j['card'] else '다름'}", flush=True)
    if not ok: raise W.Stop("재조회가 계획과 다름 — 멈춤")
    return rows

with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(W.CDP).contexts[0]
    sa = W.open_slip(c); sa.bring_to_front()
    cur_date = None
    for j in jobs:
        if j["date"] != cur_date:
            W.show_period(sa, j["date"][4:], j["date"][4:]); cur_date = j["date"]
        g, idx = slip(sa, j)
        dr = [i for i in idx if str(g[i]["ty_gubn"]) == "3"]; cr = [i for i in idx if str(g[i]["ty_gubn"]) == "4"]
        if not dr or len(cr) != 1 or amt(g[cr[0]]) != j["card"]:
            raise W.Stop(f"{j['date']}-{j['no']} 전표 모양이 미리보기와 다름")
        y = [i for i in dr if g[i]["cd_acctit"] == "25400"]
        if j["kind"] == "계정만":
            want = [("82100", j["card"])]
            print(f"{j['date']}-{j['no']} 산재 25400→82100", flush=True)
            if a.apply and y:
                put(sa, y[0], "cd_acctit", "82100"); check(sa, j, want); cur_date = None
            continue
        want = [("25400", j["P"]), (j["acct"], j["ex"]), ("83100", j["fee"])] + ([("81700", j["L"])] if j["L"] else [])
        if len(y) != 1: raise W.Stop(f"{j['date']}-{j['no']} 25400 줄 {len(y)}개")
        have = [(g[i]["cd_acctit"], amt(g[i])) for i in dr]
        todo = [w for w in want[1:] if w not in have]
        print(f"{j['date']}-{j['no']} {g[y[0]].get('nm_trade')}: 넣을 줄 {[w[0] for w in todo]}, 25400 {'줄임' if amt(g[y[0]]) != j['P'] else '그대로'}", flush=True)
        if not a.apply: continue
        tr = g[y[0]]["cd_trade"]; card_tr = g[cr[0]]["cd_trade"]; rem = g[y[0]].get("nm_remark") or ""
        for acct, v in todo:
            insert(sa, j, acct, card_tr if acct == "83100" else tr, v, "카드수수료" if acct == "83100" else ("연체금" if acct == "81700" and j["acct"] != "81700" else rem))
        g, idx = slip(sa, j)
        y = [i for i in idx if str(g[i]["ty_gubn"]) == "3" and g[i]["cd_acctit"] == "25400"]
        if amt(g[y[0]]) != j["P"]:
            W.edit(sa, y[0], "mn_bungae1", amt(g[y[0]]), j["P"])
        check(sa, j, want); cur_date = j["date"]
print("끝")

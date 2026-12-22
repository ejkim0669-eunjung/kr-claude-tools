# 아이러브안과 2026-11-30 #7 종합부동산세 — 신사동 609-4 토지 비율(546.61/887.69, 버림)로 안과분 81700 / 나머지 33800 (2026-12-20 사용자 결정, 고지서 없이)
# python -I fix_jongbu.py [--apply]   지금 모양: 차 33800 전액 / 대 10300. → 33800 줄 자리에 Insert 로 81700 줄(안과분) 넣고 33800 을 나머지로 줄임, 적요 둘 다 고침.
import sys, math, argparse
sys.path.insert(0, r"C:\hometax-axtax")
from playwright.sync_api import sync_playwright
import wehago_research_salary_axtax as W
sys.stdout.reconfigure(encoding="utf-8")
W.FIRM = "아이러브안과의원"
D, NO, R = "20261130", 7, 546.61 / 887.69
RM_IN, RM_OUT = "종합부동산세 안과분(546.61/887.69)", "종합부동산세 안과외(546.61/887.69)"
ap = argparse.ArgumentParser(); ap.add_argument("--apply", action="store_true"); a = ap.parse_args()
amt = lambda r: int(str(r.get("mn_bungae1") or r.get("mn_bungae2") or 0).replace(",", "") or 0)
grid = lambda sa: sa.evaluate("() => Grids.getActiveGrid().getDataProvider().getJsonRows(0, -1)")
slip = lambda g: [i for i, r in enumerate(g) if str(r.get("da_date")) == D and int(r.get("no_acct") or 0) == NO]
dr = lambda g: sorted((g[i]["cd_acctit"], amt(g[i]), str(g[i].get("nm_remark") or "").strip()) for i in slip(g) if str(g[i]["ty_gubn"]) == "3")

with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(W.CDP).contexts[0]
    t = [x for x in c.pages if "/account/SABK0102" in x.url]
    sa = t[0] if len(t) == 1 else W.open_slip(c); sa.bring_to_front()
    h = sa.evaluate("()=>document.body.innerText.slice(0,400)")
    if W.FIRM not in h or "(급여)" in h: raise W.Stop("일반전표 탭이 다른 회사")
    g = W.show_period(sa, D[4:], D[4:]); idx = slip(g)
    cr = [i for i in idx if str(g[i]["ty_gubn"]) == "4"]
    tot = sum(amt(g[i]) for i in cr)
    keep = math.floor(tot * R); out = tot - keep
    want = sorted([("81700", keep, RM_IN), ("33800", out, RM_OUT)])
    if dr(g) == want: print("이미 됨"); raise SystemExit
    d = [i for i in idx if str(g[i]["ty_gubn"]) == "3"]
    if len(cr) != 1 or len(d) != 1 or g[d[0]]["cd_acctit"] != "33800" or amt(g[d[0]]) != tot:
        raise W.Stop(f"전표 모양이 예상과 다름 (차변 {[(x[0], len(str(x[1]))) for x in dr(g)]}, 대변 {len(cr)}줄)")
    print(f"{D}-{NO} 종부세 합 {len(str(tot))}자리 → 81700 안과분 {len(str(keep))}자리 + 33800 {len(str(out))}자리", flush=True)
    if not a.apply: raise SystemExit
    d = d[0]
    sa.evaluate(f"() => {{ const g = Grids.getActiveGrid(); g.setCurrent({{dataRow: {d}, column: 'cd_acctit'}}); g.setFocus(); }}"); sa.wait_for_timeout(800)
    sa.keyboard.press("Insert"); sa.wait_for_timeout(1500)
    dl = [t_.strip()[:60] for t_ in sa.locator(".WSC_LUXDialog:visible, .WSC_LUXDraggableDialog:visible").all_inner_texts()]
    if dl: raise W.Stop(f"Insert 뒤 창 {dl}")
    g = grid(sa); new = [i for i, r in enumerate(g) if r.get("lineInsert") == "1"]
    if new != [d] or int(g[d].get("no_acct") or 0) != NO: raise W.Stop(f"새 줄 위치 {new} — {d} 아님")
    for col, v in (("ty_gubn", "3"), ("cd_acctit", "81700"), ("mn_bungae1", keep), ("nm_remark", RM_IN)):
        now = str(grid(sa)[d].get(col) or "").replace(",", "")
        if now != str(v): W.edit(sa, d, col, "" if now in ("0", "None") else now, v)
    g = grid(sa); k = [i for i in slip(g) if str(g[i]["ty_gubn"]) == "3" and g[i]["cd_acctit"] == "33800"]
    if len(k) != 1: raise W.Stop(f"33800 줄 {len(k)}개")
    W.edit(sa, k[0], "mn_bungae1", amt(g[k[0]]), out)
    g = grid(sa); k = [i for i in slip(g) if str(g[i]["ty_gubn"]) == "3" and g[i]["cd_acctit"] == "33800"]
    W.edit(sa, k[0], "nm_remark", str(g[k[0]].get("nm_remark") or "").strip(), RM_OUT)
    sa.wait_for_timeout(1500)
    g = W.show_period(sa, D[4:], D[4:])
    ok = dr(g) == want and sum(amt(g[i]) for i in slip(g) if str(g[i]["ty_gubn"]) == "4") == tot
    print("재조회", "같음" if ok else f"다름 {[(x[0], len(str(x[1])), x[2]) for x in dr(g)]}")
    if not ok: raise W.Stop("재조회가 계획과 다름")

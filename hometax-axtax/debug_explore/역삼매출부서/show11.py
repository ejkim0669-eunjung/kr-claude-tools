"""본점 매입매출전표 11월 조회 → 부서 빈 매출 줄 보이기(읽기만, 첫 줄에 커서)."""
import sys, json, os
sys.path.insert(0, r"C:\hometax-axtax"); sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
import wehago_yeoksam_ar_axtax as Y, wehago_research_salary_axtax as W, ilove_slip_axtax as L
L.YEAR = 2026; H = os.path.dirname(os.path.abspath(__file__)); led = json.load(open(os.path.join(H, "ledger.json"), encoding="utf-8"))
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(W.CDP).contexts[0]; c.set_default_timeout(10000)
    T = [x for x in c.pages if "smarta.wehago.com/#/smarta/account" in x.url and "SAAC" not in x.url and Y.tab_title_ok(x.title())]
    assert len(T) == 1; sa = T[0]; sa.bring_to_front()
    if "SABK0103" not in sa.url:
        sa.evaluate("() => { const h = location.hash, q = h.indexOf('?'); location.hash = '#/smarta/account/SABK0103' + (q >= 0 ? h.slice(q) : ''); }"); sa.wait_for_timeout(7000)
        L.cancel_cfg(sa); sa.get_by_text("기간", exact=True).first.click(); sa.wait_for_timeout(1200)
    R = L.query(sa, 11)[0]
    I = [i for i, r in enumerate(R) if str(r["ty_mth2"]) == "11" and not (r.get("cd_dept") or "").strip()]
    print("11월", len(R), "줄, 매출", sum(str(r["ty_mth2"]) == "11" for r in R), "부서 빈 줄", len(I))
    for i in I:
        r = R[i]; old = sorted({(str(x["da_date_all"])[:6], x["nm_dept"], k) for k, V in led.items() for x in V if x.get("da_date_all") and str(x["cd_trade"]).zfill(10) == r["cd_trade"] and "기장" in (x["nm_remark"] or "") and float(x.get("mn_bungae_cha") or 0)}, key=str)
        print(r["da_date"], int(r["no_acct"]), r["cd_trade"][-5:], r["nm_trade"], "|", r["nm_good"], "|", old)
    if I: sa.evaluate(f"() => {{ const g = Grids.getActiveGrid(); g.setFocus(); g.setCurrent({{dataRow: {I[0]}, column: 'nm_trade'}}); }}"); sa.wait_for_timeout(2000)
    sa.screenshot(path=os.path.join(H, "nov.png"))

# 6월 재조회 → 6/29 50001·6/30 줄 위 표 값과 아래 분개 (읽기만) — 2026-12-10
import sys, os
sys.path.insert(0, r"C:\hometax-axtax")
from playwright.sync_api import sync_playwright
import wehago_research_salary_axtax as W, ilove_slip_axtax as L
sys.stdout.reconfigure(encoding="utf-8")
W.FIRM = "한신소망사랑"; L.YEAR = 2026
HERE = os.path.dirname(os.path.abspath(__file__))
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(W.CDP).contexts[0]
    sa, _ = W.firm_tab(c, "account"); sa.bring_to_front()
    if "SABK0103" not in sa.url:   # 일반전표 등 다른 화면이면 매입매출전표로
        sa.evaluate("() => { const h = location.hash, q = h.indexOf('?'); location.hash = '#/smarta/account/SABK0103' + (q >= 0 ? h.slice(q) : ''); }"); sa.wait_for_timeout(7000)
        L.cancel_cfg(sa); sa.get_by_text("기간", exact=True).first.click(); sa.wait_for_timeout(1500)
    rows, _ = L.query(sa, 6)
    for dt in ("20260629", "20260630"):
        i = [k for k, r in enumerate(rows) if str(r.get("da_date")) == dt]
        for k in i:
            r = rows[k]; print(dt, r["no_acct"], "유형", r["ty_mth2"], r["nm_good"], r["mn_mnam"], r["mn_vat"], r["mn_sum"])
            sa.mouse.click(320, 265); sa.wait_for_timeout(1000)
            sa.evaluate(f"() => {{ const g = Grids.getActiveGrid(); g.setFocus(); g.setCurrent({{dataRow: {k}, column: 'nm_trade'}}); }}"); sa.wait_for_timeout(2500)
            sa.mouse.click(800, 569); sa.wait_for_timeout(1500)
            for x in sa.evaluate("() => Grids.getActiveGrid().getDataProvider().getJsonRows(0, -1)"):
                if x.get("no_acct") or x.get("ty_gubn"):
                    print("   ", x.get("no_acct"), x.get("ty_gubn"), x.get("cd_acctit"), x.get("nm_acctit"), x.get("mn_bungae1"), x.get("mn_bungae2"), x.get("cd_trade"), x.get("nm_remark"))
    sa.screenshot(path=os.path.join(HERE, "재조회.png"))

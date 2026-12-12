# 매입매출전표 6/29 50001 위 표 칸 이름·값 보기 + 유형 칸 캡처 (읽기만) — 2026-12-10
import sys, os, json
sys.path.insert(0, r"C:\hometax-axtax")
from playwright.sync_api import sync_playwright
import wehago_research_salary_axtax as W, ilove_slip_axtax as L
sys.stdout.reconfigure(encoding="utf-8")
W.FIRM = "한신소망사랑"; L.YEAR = 2026
HERE = os.path.dirname(os.path.abspath(__file__))
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(W.CDP).contexts[0]
    sa, _ = W.firm_tab(c, "account"); sa.bring_to_front()
    if "SABK0103" not in sa.url:
        sa.evaluate("() => { const h = location.hash, q = h.indexOf('?'); location.hash = '#/smarta/account/SABK0103' + (q >= 0 ? h.slice(q) : ''); }"); sa.wait_for_timeout(7000)
        L.cancel_cfg(sa); sa.get_by_text("기간", exact=True).first.click(); sa.wait_for_timeout(1500)
    rows, _ = L.query(sa, 6)
    i = [k for k, r in enumerate(rows) if str(r.get("da_date")) == "20260629" and str(int(r.get("no_acct"))) == "50001"]
    print("줄", i)
    sa.mouse.click(320, 265); sa.wait_for_timeout(1200)
    sa.evaluate(f"() => {{ const g = Grids.getActiveGrid(); g.setFocus(); g.setCurrent({{dataRow: {i[0]}, column: 'ty_mth2'}}); }}"); sa.wait_for_timeout(2000)
    cols = sa.evaluate("() => Grids.getActiveGrid().getColumns().filter(c=>c.visible!==false).map(c => [c.name, (c.header&&c.header.text)||''])")
    r = sa.evaluate(f"() => Grids.getActiveGrid().getDataProvider().getJsonRow({i[0]})")
    sa.screenshot(path=os.path.join(HERE, "유형칸.png"))
print(cols)
print({k: v for k, v in r.items() if k not in ("nm_trade", "no_biz", "no_bisocial", "sa_addr", "nm_ceo") and v not in (None, "", 0, "0") and not str(k).startswith("mn_")})

# ★쓰기 3단계: 아래 분개 차변 146 상품 → 201 토지 (불공 바꾼 뒤 위하고가 만든 줄) — 2026-12-10
import sys, os, json
sys.path.insert(0, r"C:\hometax-axtax")
from playwright.sync_api import sync_playwright
import wehago_research_salary_axtax as W
sys.stdout.reconfigure(encoding="utf-8")
W.FIRM = "한신소망사랑"
HERE = os.path.dirname(os.path.abspath(__file__))
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(W.CDP).contexts[0]
    sa, _ = W.firm_tab(c, "account"); sa.bring_to_front()
    sa.mouse.click(800, 569); sa.wait_for_timeout(1500)
    cols = sa.evaluate("() => Grids.getActiveGrid().getColumns().filter(c=>c.visible!==false).map(c => c.name)")
    low = sa.evaluate("() => Grids.getActiveGrid().getDataProvider().getJsonRows(0, -1)")
    print("칸", cols)
    for r in low: print({k: r.get(k) for k in ("no_acct", "da_date", "ty_gubn", "cd_acctit", "nm_acctit", "cd_trade", "nm_remark")})
    real = [r for r in low if r.get("no_acct")]
    if len(real) != 1 or str(real[0]["cd_acctit"]) != "14600" or str(real[0].get("no_acct")) != "50001":
        raise SystemExit("아래 표가 예상(50001 상품 한 줄)과 다름 — 멈춤")
    W.edit(sa, 0, "cd_acctit", "14600", "201")
    r = sa.evaluate("() => Grids.getActiveGrid().getDataProvider().getJsonRow(0)")
    print("고친 뒤", r.get("cd_acctit"), r.get("nm_acctit"))
    sa.screenshot(path=os.path.join(HERE, "분개_토지.png"))

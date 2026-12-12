# ★쓰기: 되돌림 분개 — 146 상품 → 831 지급수수료, 빈 줄 구분 4(대변, 위하고가 원래 대변 선급금 채움) — 2026-12-10
import sys, os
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
    low = sa.evaluate("() => Grids.getActiveGrid().getDataProvider().getJsonRows(0, -1)")
    real = [r for r in low if r.get("no_acct")]
    acc = [str(r["cd_acctit"]) for r in real]
    if acc != ["13500", "14600"] or any(str(r["no_acct"]) != "50001" for r in real) or low[2].get("no_acct"):
        raise SystemExit(f"아래 표가 예상(부가세대급금·상품 + 빈 줄)과 다름 {acc} — 멈춤")
    W.edit(sa, 1, "cd_acctit", "14600", "831")
    got = sa.evaluate("() => Grids.getActiveGrid().getDataProvider().getJsonRow(1)")
    if str(got.get("cd_acctit")) != "83100": raise SystemExit(f"계정 {got.get('cd_acctit')} — 멈춤")
    print("1줄 →", got.get("cd_acctit"), got.get("nm_acctit"))
    W.edit(sa, 2, "ty_gubn", "", "4"); sa.wait_for_timeout(2500)
    sa.screenshot(path=os.path.join(HERE, "되돌림_분개.png"))
    print("끝 — 재조회로 확인")

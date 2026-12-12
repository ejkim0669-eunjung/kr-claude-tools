# ★쓰기: 6/29 50001 아래 분개 빈 줄에 구분4 → 계정131 → (칸마다 확인하며) 금액·적요, Enter 로 차례 입력 — 2026-12-10
import sys, os
sys.path.insert(0, r"C:\hometax-axtax")
from playwright.sync_api import sync_playwright
import wehago_research_salary_axtax as W
sys.stdout.reconfigure(encoding="utf-8")
W.FIRM = "한신소망사랑"
HERE = os.path.dirname(os.path.abspath(__file__))
cur = lambda sa: sa.evaluate("() => Grids.getActiveGrid().getCurrent().column")
low = lambda sa: sa.evaluate("() => Grids.getActiveGrid().getDataProvider().getJsonRows(0, -1)")
def warn(sa):
    if sa.get_by_text("불가능", exact=False).locator("visible=true").count():
        sa.get_by_role("button", name="확인", exact=True).locator("visible=true").last.click(); sa.wait_for_timeout(1500); print("  경고 닫음")
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(W.CDP).contexts[0]
    sa, _ = W.firm_tab(c, "account"); sa.bring_to_front()
    sa.mouse.click(320, 265); sa.wait_for_timeout(1200)
    top = sa.evaluate("() => Grids.getActiveGrid().getDataProvider().getJsonRows(0, -1)")
    i = [k for k, r in enumerate(top) if str(r.get("da_date")) == "20260629" and str(r.get("no_acct")) == "50001"]
    if len(i) != 1 or top[i[0]]["ty_mth2"] != "51": raise SystemExit("6/29 줄 아님 — 멈춤")
    sa.evaluate(f"() => {{ const g = Grids.getActiveGrid(); g.setFocus(); g.setCurrent({{dataRow: {i[0]}, column: 'nm_trade'}}); }}"); sa.wait_for_timeout(2500)
    sa.mouse.click(800, 569); sa.wait_for_timeout(1500)
    L = low(sa); real = [r for r in L if r.get("no_acct")]
    print("지금 분개", [(r["ty_gubn"], r["cd_acctit"]) for r in real])
    if [str(r["cd_acctit"]) for r in real] != ["13500", "20100"] or any(str(r["no_acct"]) != "50001" for r in real): raise SystemExit("분개가 예상(부가세대급금·토지)과 다름 — 멈춤")
    amt = str(int(real[0]["mn_bungae1"]) + int(real[1]["mn_bungae1"]))
    n = len(real)
    sa.evaluate(f"() => {{ const g = Grids.getActiveGrid(); g.setFocus(); g.setCurrent({{dataRow: {n}, column: 'ty_gubn'}}); }}"); sa.wait_for_timeout(800)
    for val in ("4", "131"):
        c0 = cur(sa); sa.keyboard.type(val, delay=120); sa.wait_for_timeout(1200); sa.keyboard.press("Enter"); sa.wait_for_timeout(2000); warn(sa)
        print(f"  {c0} ← {val}, 다음 칸 {cur(sa)}")
    r = low(sa)[n]; print("  줄", r.get("ty_gubn"), r.get("cd_acctit"), r.get("nm_acctit"), r.get("mn_bungae2"), r.get("cd_trade"))
    if str(r.get("cd_acctit")) != "13100": raise SystemExit("계정이 131 아님 — 멈춤")
    sa.screenshot(path=os.path.join(HERE, "되돌림_대변1.png"))

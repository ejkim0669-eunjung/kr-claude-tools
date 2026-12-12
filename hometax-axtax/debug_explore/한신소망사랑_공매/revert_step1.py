# ★쓰기: 6/29 50001 수임료 유형 54→51 → 뜨는 창·아래 분개 캡처, 거기서 멈춤 — 2026-12-10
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
    sa.mouse.click(320, 265); sa.wait_for_timeout(1200)
    rows = sa.evaluate("() => Grids.getActiveGrid().getDataProvider().getJsonRows(0, -1)")
    i = [k for k, r in enumerate(rows) if str(r.get("da_date")) == "20260629" and str(r.get("no_acct")) == "50001"]
    if len(i) != 1 or rows[i[0]]["ty_mth2"] != "54" or rows[i[0]]["nm_good"] != "수임료":
        raise SystemExit("대상 줄이 하나가 아니거나 유형이 54 아님 — 멈춤")
    sa.mouse.click(320, 265); sa.wait_for_timeout(1200)
    sa.evaluate(f"() => {{ const g = Grids.getActiveGrid(); g.setFocus(); g.setCurrent({{dataRow: {i[0]}, column: 'ty_mth2'}}); }}"); sa.wait_for_timeout(1500)
    sa.evaluate("() => Grids.getActiveGrid().showEditor()"); sa.wait_for_timeout(800)
    el = sa.evaluate("() => { const e = document.activeElement; return {tag: e.tagName, v: e.tagName === 'INPUT' ? e.value : null}; }")
    print("편집칸", el)
    if el["tag"] != "INPUT" or el["v"] != "54": raise SystemExit("편집칸 값이 54 아님 — 멈춤")
    sa.evaluate("() => document.activeElement.select()")
    sa.keyboard.press("Backspace"); sa.keyboard.insert_text("51"); sa.wait_for_timeout(1500)
    sa.keyboard.press("Enter"); sa.wait_for_timeout(3000)
    print("창", [t[:300] for t in sa.locator(".WSC_LUXDialog:visible, .WSC_LUXDraggableDialog:visible").all_inner_texts()])
    sa.screenshot(path=os.path.join(HERE, "되돌림_유형.png"))

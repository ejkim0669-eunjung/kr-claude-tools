# ★쓰기: 경상농산 11/15 50001 유형 51→54, 불공제사유 4.면세사업 — 승인 2026-12-24 (화면지도 22-9)
import sys, os
sys.path.insert(0, r"C:\hometax-axtax")
from playwright.sync_api import sync_playwright
import wehago_research_salary_axtax as W, ilove_slip_axtax as L
sys.stdout.reconfigure(encoding="utf-8")
W.FIRM = "경상농산"; L.YEAR = 2026
HERE = os.path.dirname(os.path.abspath(__file__))
DL = ".WSC_LUXDialog:visible, .WSC_LUXDraggableDialog:visible"
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(W.CDP).contexts[0]
    sa, _ = W.firm_tab(c, "account"); sa.bring_to_front()
    if "SABK0103" not in sa.url: raise SystemExit("매입매출전표 아님 — 멈춤")
    shot = lambda n: sa.screenshot(path=os.path.join(HERE, n + ".png"))
    L.query(sa, 11)
    sa.mouse.click(320, 265); sa.wait_for_timeout(1200)
    rows = sa.evaluate("() => Grids.getActiveGrid().getDataProvider().getJsonRows(0, -1)")
    hit = [k for k, r in enumerate(rows) if str(r.get("sq_acttax1")) == "1526"]
    if len(hit) != 1: raise SystemExit(f"대상 줄 {len(hit)}개 — 멈춤")
    i = hit[0]; r = rows[i]
    if (str(r["ty_mth2"]), str(r["da_date"]), str(int(r["no_acct"])), str(r["nm_good"]).strip()) != ("51", "20261115", "50001", "관리비") or "가락" not in r["nm_trade"]:
        raise SystemExit("대상 줄 내용이 예상과 다름 — 멈춤")
    sa.evaluate(f"() => {{ const g = Grids.getActiveGrid(); g.setFocus(); g.setCurrent({{dataRow: {i}, column: 'ty_mth2'}}); }}"); sa.wait_for_timeout(1500)
    cur = sa.evaluate("() => Grids.getActiveGrid().getCurrent()")
    if cur.get("dataRow") != i or cur.get("column", cur.get("fieldName")) != "ty_mth2": raise SystemExit(f"선택 칸이 다름 {cur} — 멈춤")
    sa.evaluate("() => Grids.getActiveGrid().showEditor()"); sa.wait_for_timeout(800)
    el = sa.evaluate("() => { const e = document.activeElement; return {tag: e.tagName, v: e.tagName === 'INPUT' && e.type !== 'password' ? e.value : null}; }")
    print("편집칸", el)
    if el["tag"] != "INPUT" or not str(el["v"]).startswith("51"): raise SystemExit("편집칸이 51 아님 — 멈춤")
    sa.evaluate("() => document.activeElement.select()")
    sa.keyboard.press("Backspace"); sa.keyboard.insert_text("54"); sa.wait_for_timeout(1500)
    sa.keyboard.press("Enter"); sa.wait_for_timeout(2500); shot("1_엔터후")
    dlg = sa.locator(DL).filter(has_text="불공제사유선택")
    if dlg.count() != 1: raise SystemExit(f"불공제사유 창 {dlg.count()}개 — 멈춤")
    it = dlg.get_by_text("4.면세사업", exact=False)
    txt = [t.strip() for t in it.all_inner_texts()]; print("사유 항목", txt)
    if it.count() != 1: raise SystemExit("면세사업 항목이 하나가 아님 — 멈춤(창 열린 채)")
    it.click(); sa.wait_for_timeout(800); shot("2_사유고름")
    dlg.locator("button", has_text="선택").first.click(); sa.wait_for_timeout(3000); shot("3_선택후")
    print("창", [t[:200] for t in sa.locator(DL).all_inner_texts()])

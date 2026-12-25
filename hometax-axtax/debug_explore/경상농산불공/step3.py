# ★쓰기: 11/15 50001 빈 줄에 대변 253 미지급금(수정 전과 같은 거래처·금액·적요) — 승인 2026-12-24
import sys, os, json
sys.path.insert(0, r"C:\hometax-axtax")
from playwright.sync_api import sync_playwright
import wehago_research_salary_axtax as W, ilove_slip_axtax as L
sys.stdout.reconfigure(encoding="utf-8")
W.FIRM = "경상농산"; L.YEAR = 2026
HERE = os.path.dirname(os.path.abspath(__file__))
old = [l for l in json.load(open(os.path.join(HERE, "state_수정전.json"), encoding="utf-8"))["11-50001"]["lines"] if str(l["ty_gubn"]) == "4"]
assert len(old) == 1 and old[0]["cd_acctit"] == "25300"
AMT = str(int(float(old[0]["mn_bungae2"])))
DL = ".WSC_LUXDialog:visible, .WSC_LUXDraggableDialog:visible"
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(W.CDP).contexts[0]
    sa, _ = W.firm_tab(c, "account"); sa.bring_to_front()
    low = lambda: sa.evaluate("() => Grids.getActiveGrid().getDataProvider().getJsonRows(0, -1)")
    col = lambda: sa.evaluate("() => { const x = Grids.getActiveGrid().getCurrent(); return [x.dataRow, x.column || x.fieldName]; }")
    val = lambda r, k: str(r.get(k) or "").replace(",", "").strip()
    L.query(sa, 11)
    i = L.row_index(sa, "1526")
    sa.evaluate("() => Grids.getActiveGrid().setCurrent({dataRow: %d, column: 'nm_trade'})" % (0 if i else 1)); sa.wait_for_timeout(1500)
    sa.evaluate(f"() => Grids.getActiveGrid().setCurrent({{dataRow: {i}, column: 'nm_trade'}})"); sa.wait_for_timeout(2500)
    b = sa.evaluate("()=>[...document.querySelectorAll('canvas')].map(e=>{const b=e.getBoundingClientRect();return [b.x,b.y,b.width,b.height]}).filter(b=>b[2]>500&&b[3]>100).sort((a,b)=>a[1]-b[1]).pop()")
    sa.mouse.click(b[0] + b[2] * 0.47, b[1] + 40); sa.wait_for_timeout(1500)
    rs = low()
    if len(rs) != 2 or val(rs[0], "cd_acctit") != "81900" or val(rs[0], "no_acct") != "50001" or val(rs[1], "cd_acctit") or val(rs[0], "mn_bungae1").split(".")[0] != AMT:
        raise SystemExit("아래 표가 예상(지급임차료 한 줄 + 빈 줄)과 다름 — 멈춤")
    sa.evaluate("() => { const g = Grids.getActiveGrid(); g.setFocus(); g.setCurrent({dataRow: 1, column: 'ty_gubn'}); }"); sa.wait_for_timeout(800)
    sa.keyboard.type("4", delay=120); sa.wait_for_timeout(1200); sa.keyboard.press("Enter"); sa.wait_for_timeout(1500)
    print("구분 뒤", col())
    if col() != [1, "cd_acctit"]:
        sa.screenshot(path=os.path.join(HERE, "5_멈춤.png")); raise SystemExit("계정 칸이 아님 — 멈춤")
    sa.keyboard.type("253", delay=120); sa.wait_for_timeout(1500); sa.keyboard.press("Enter"); sa.wait_for_timeout(2500)
    sa.screenshot(path=os.path.join(HERE, "5_계정뒤.png"))
    print("창", [t[:100] for t in sa.locator(DL).all_inner_texts()], "칸", col())
    rs = low()
    for r in rs: print({k: r.get(k) for k in ("no_acct", "ty_gubn", "cd_acctit", "nm_acctit", "cd_trade", "nm_remark")}, "대변금액 같음" if val(r, "mn_bungae2").split(".")[0] == AMT else "대변금액 " + ("빈칸" if not val(r, "mn_bungae2") else "다름"))

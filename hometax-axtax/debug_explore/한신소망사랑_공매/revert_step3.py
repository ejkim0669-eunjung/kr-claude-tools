# ★쓰기: 경고 '확인' → 831 지급수수료 → 201 토지, 대변 줄 131 선급금·금액·거래처·적요 — 2026-12-10
import sys, os
sys.path.insert(0, r"C:\hometax-axtax")
from playwright.sync_api import sync_playwright
import wehago_research_salary_axtax as W
sys.stdout.reconfigure(encoding="utf-8")
W.FIRM = "한신소망사랑"
HERE = os.path.dirname(os.path.abspath(__file__))
row = lambda sa, i: sa.evaluate(f"() => Grids.getActiveGrid().getDataProvider().getJsonRow({i})")
def warn(sa):
    w = sa.get_by_text("거래처 수정이 불가능", exact=False).locator("visible=true")
    if w.count():
        sa.get_by_role("button", name="확인", exact=True).locator("visible=true").last.click(); sa.wait_for_timeout(1500); return True
def put(sa, i, col, val):
    cur = str(row(sa, i).get(col) or "").replace(",", "")
    if cur == str(val): print(" ", col, "이미 같음"); return
    W.edit(sa, i, col, "" if cur == "None" else cur, val)
    print(" ", col, "→", row(sa, i).get(col))
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(W.CDP).contexts[0]
    sa, _ = W.firm_tab(c, "account"); sa.bring_to_front()
    print("경고 닫음", warn(sa))
    sa.mouse.click(800, 569); sa.wait_for_timeout(1500)
    low = sa.evaluate("() => Grids.getActiveGrid().getDataProvider().getJsonRows(0, -1)")
    print([(r.get("no_acct"), r.get("ty_gubn"), r.get("cd_acctit")) for r in low[:4]])
    if [str(r.get("cd_acctit")) for r in low[:2]] != ["13500", "83100"]: raise SystemExit("앞 두 줄이 예상과 다름 — 멈춤")
    amt = str(int(low[1]["mn_bungae1"]) + int(low[0]["mn_bungae1"])); trade = low[1]["cd_trade"]
    put(sa, 1, "cd_acctit", "201")
    if str(row(sa, 1).get("cd_acctit")) != "20100": raise SystemExit("토지로 안 바뀜 — 멈춤")
    put(sa, 2, "ty_gubn", "4")
    put(sa, 2, "cd_acctit", "131")
    if str(row(sa, 2).get("cd_acctit")) != "13100": raise SystemExit(f"대변 계정 {row(sa, 2).get('cd_acctit')} — 멈춤")
    put(sa, 2, "mn_bungae2", amt)
    if warn(sa): print("  (경고 창 또 뜸 — 닫음)")
    if str(row(sa, 2).get("cd_trade") or "") != str(trade):
        put(sa, 2, "cd_trade", trade); warn(sa)
    put(sa, 2, "nm_remark", "수임료"); warn(sa)
    sa.screenshot(path=os.path.join(HERE, "되돌림_분개2.png"))

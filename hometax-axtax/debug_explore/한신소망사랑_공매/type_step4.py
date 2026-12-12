# ★쓰기 4단계: 아래 분개 빈 줄에 대변 131 선급금(법무법인 통일, 적요 수임료) 차변과 같은 금액 — 2026-12-10
import sys, os
sys.path.insert(0, r"C:\hometax-axtax")
from playwright.sync_api import sync_playwright
import wehago_research_salary_axtax as W
sys.stdout.reconfigure(encoding="utf-8")
W.FIRM = "한신소망사랑"
HERE = os.path.dirname(os.path.abspath(__file__))
row = lambda sa, i: sa.evaluate(f"() => Grids.getActiveGrid().getDataProvider().getJsonRow({i})")


def put(sa, i, col, val):
    cur = str(row(sa, i).get(col) or "").replace(",", "")
    if cur == str(val):
        print(" ", col, "이미", val); return
    W.edit(sa, i, col, "" if cur == "None" else cur, val)
    print(" ", col, "→", row(sa, i).get(col))


with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(W.CDP).contexts[0]
    sa, _ = W.firm_tab(c, "account"); sa.bring_to_front()
    sa.mouse.click(800, 569); sa.wait_for_timeout(1500)
    low = sa.evaluate("() => Grids.getActiveGrid().getDataProvider().getJsonRows(0, -1)")
    if len(low) < 2 or str(low[0].get("cd_acctit")) != "20100" or low[1].get("no_acct"):
        raise SystemExit("아래 표가 예상(토지 한 줄 + 빈 줄)과 다름 — 멈춤")
    amt = str(int(low[0]["mn_bungae1"]))
    trade = low[0]["cd_trade"]
    put(sa, 1, "ty_gubn", "4")
    put(sa, 1, "cd_acctit", "131")
    if str(row(sa, 1).get("cd_acctit")) != "13100":
        raise SystemExit(f"계정이 {row(sa, 1).get('cd_acctit')} — 멈춤")
    put(sa, 1, "mn_bungae2", amt)
    put(sa, 1, "cd_trade", trade)
    put(sa, 1, "nm_remark", "수임료")
    sa.screenshot(path=os.path.join(HERE, "분개_선급금.png"))
    for r in sa.evaluate("() => Grids.getActiveGrid().getDataProvider().getJsonRows(0, -1)"):
        print({k: r.get(k) for k in ("no_acct", "ty_gubn", "cd_acctit", "nm_acctit", "cd_trade", "nm_remark")}, "금액같음" if str(int(r.get("mn_bungae1") or r.get("mn_bungae2") or 0)) == amt else "")

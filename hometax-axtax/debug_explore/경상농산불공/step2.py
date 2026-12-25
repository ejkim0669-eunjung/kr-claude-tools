# ★쓰기: 아래 분개 146 상품 → 819 지급임차료, 빈 줄 구분 4 → 원래 대변(253) 자동 채움 — 승인 2026-12-24
import sys, os
sys.path.insert(0, r"C:\hometax-axtax")
from playwright.sync_api import sync_playwright
import wehago_research_salary_axtax as W
sys.stdout.reconfigure(encoding="utf-8")
W.FIRM = "경상농산"
HERE = os.path.dirname(os.path.abspath(__file__))
G = "Grids.getActiveGrid().getDataProvider()"
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(W.CDP).contexts[0]
    sa, _ = W.firm_tab(c, "account"); sa.bring_to_front()
    low = lambda: sa.evaluate(f"() => {G}.getJsonRows(0, -1)")
    show = lambda: [print("  ", {k: r.get(k) for k in ("no_acct", "ty_gubn", "cd_acctit", "nm_acctit", "cd_trade")}) for r in low()]
    b = sa.evaluate("()=>[...document.querySelectorAll('canvas')].map(e=>{const b=e.getBoundingClientRect();return [b.x,b.y,b.width,b.height]}).filter(b=>b[2]>500&&b[3]>100).sort((a,b)=>a[1]-b[1]).pop()")
    sa.mouse.click(b[0] + b[2] * 0.47, b[1] + 40); sa.wait_for_timeout(1500)   # 아래 표(캔버스 중 맨 아래) 첫 줄
    rs = low(); real = [r for r in rs if r.get("cd_acctit")]
    if len(rs) > 5 or len(real) != 1 or str(real[0]["cd_acctit"]) != "14600" or str(real[0].get("no_acct")) != "50001" or "가락" not in str(real[0].get("nm_trade")):
        show() if len(rs) <= 5 else None
        raise SystemExit("아래 표가 예상(50001 상품 한 줄)과 다름 — 멈춤")
    W.edit(sa, 0, "cd_acctit", "14600", "819")
    show()
    rs = low()
    if str(rs[0]["cd_acctit"]) != "81900": raise SystemExit("지급임차료로 안 바뀜 — 멈춤")
    if len(rs) < 2 or rs[1].get("cd_acctit"): raise SystemExit("둘째 줄이 빈 줄이 아님 — 멈춤")
    try: W.edit(sa, 1, "ty_gubn", "", "4")
    finally: sa.screenshot(path=os.path.join(HERE, "4_대변.png"))

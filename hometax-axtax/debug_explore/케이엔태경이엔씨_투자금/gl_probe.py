# 일반전표입력 2026-02-06 하루 조회 → 줄 수·맨 아래 빈 줄·칸 이름(읽기만) — 2026-12-10
import sys, os, json
sys.path.insert(0, r"C:\hometax-axtax")
from playwright.sync_api import sync_playwright
import wehago_research_salary_axtax as W
sys.stdout.reconfigure(encoding="utf-8")
W.FIRM = "케이엔태경이엔씨"
HERE = os.path.dirname(os.path.abspath(__file__))
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(W.CDP).contexts[0]
    for pg in c.pages:   # 원장 탭은 닫음(회계 탭 하나만)
        if "/account/SABK0107" in pg.url: pg.close()
    sa = W.open_slip(c); sa.bring_to_front()
    rows = W.show_period(sa, "0206", "0206")
    info = sa.evaluate("""() => { const g = Grids.getActiveGrid(), dp = g.getDataProvider();
      const n = dp.getRowCount(); const st = []; for (let i = 0; i < n; i++) st.push(dp.getRowState(i));
      return {n, st, cols: g.getColumns().filter(c=>c.visible!==false).map(c => [c.name, c.fieldName, (c.header&&c.header.text)||'']), last: dp.getJsonRow(n-1)}; }""")
    sa.screenshot(path=os.path.join(HERE, "일반전표_0206.png"))
json.dump(info, open(os.path.join(HERE, "일반전표_칸.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
print("줄", info["n"], "상태", info["st"]); print("칸", info["cols"]); print("마지막 줄", {k: v for k, v in info["last"].items() if v not in (None, "")})

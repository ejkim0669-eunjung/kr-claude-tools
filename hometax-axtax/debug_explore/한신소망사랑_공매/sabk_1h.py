# 신고서 탭 닫고, 매입매출전표 1~6월 전체 줄 저장 → 유형별 공급가·세액 합 (읽기만) — 2026-12-10
import sys, os, json
sys.path.insert(0, r"C:\hometax-axtax")
from playwright.sync_api import sync_playwright
import wehago_research_salary_axtax as W, ilove_slip_axtax as L
sys.stdout.reconfigure(encoding="utf-8")
W.FIRM = "한신소망사랑"; L.YEAR = 2026
HERE = os.path.dirname(os.path.abspath(__file__))
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(W.CDP).contexts[0]
    for pg in c.pages:
        if "SAVF0101" in pg.url: pg.close()
    sa, _ = W.firm_tab(c, "account"); sa.bring_to_front()
    rows = []
    for m in range(1, 7):
        r, _ = L.query(sa, m); rows += r; sa.wait_for_timeout(2000)
json.dump(rows, open(os.path.join(HERE, "매입매출_1기.json"), "w", encoding="utf-8"), ensure_ascii=False, default=str)
S = {}
for r in rows:
    k = (str(r["ty_mth"]), str(r["ty_mth2"]))
    a = S.setdefault(k, [0, 0, 0]); a[0] += 1; a[1] += int(float(r["mn_mnam"] or 0)); a[2] += int(float(r["mn_vat"] or 0))
for k, a in sorted(S.items()): print(k, a)

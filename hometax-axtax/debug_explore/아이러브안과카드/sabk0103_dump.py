# 아이러브안과의원 2026 매입매출전표 1~12월 목록(읽기만) — 카드 결제 미지급금 찾기 2026-12-16
import sys, os, json
sys.path.insert(0, r"C:\hometax-axtax")
from playwright.sync_api import sync_playwright
import wehago_research_salary_axtax as W, ilove_slip_axtax as L
sys.stdout.reconfigure(encoding="utf-8")
W.FIRM = "아이러브안과의원"; L.YEAR = 2026
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(W.CDP).contexts[0]
    t = [x for x in c.pages if "SABK0102" in x.url or "SABK0103" in x.url]
    if len(t) != 1: sys.exit(f"탭 {len(t)}개")
    sa = t[0]
    if W.FIRM not in sa.evaluate("()=>document.body.innerText.slice(0,300)"): sys.exit("상호 다름")
    sa.evaluate("() => { location.hash = location.hash.replace(/SABK\\d{4}/, 'SABK0103'); }"); sa.wait_for_timeout(7000)
    L.cancel_cfg(sa); sa.get_by_text("기간", exact=True).first.click(); sa.wait_for_timeout(1500)
    rows = []
    for m in range(1, 13):
        try:
            r, _ = L.query(sa, m); rows += r
        except SystemExit as e:
            print(m, "월", e); break
        sa.wait_for_timeout(2000)
    sa.evaluate("() => { location.hash = location.hash.replace(/SABK\\d{4}/, 'SABK0102'); }")
json.dump(rows, open("sabk0103_2026.json", "w", encoding="utf-8"), ensure_ascii=False)
print("줄", len(rows)); print("칸", list(rows[0].keys()) if rows else "-")

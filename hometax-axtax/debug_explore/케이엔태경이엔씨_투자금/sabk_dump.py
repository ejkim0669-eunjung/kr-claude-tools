# 케이엔태경이엔씨 매입매출전표 2024~2026 목록을 파일로(읽기만) — 건설중인자산 대체 조사 2026-12-10 (채권채무코드\sabk0103_dump.py 복사)
import sys, os, json, datetime
sys.path.insert(0, r"C:\hometax-axtax")
from playwright.sync_api import sync_playwright
import wehago_research_salary_axtax as W, ilove_slip_axtax as L, wehago_invest_check_axtax as I
sys.stdout.reconfigure(encoding="utf-8")
W.FIRM = "케이엔태경이엔씨"
HERE = os.path.dirname(os.path.abspath(__file__))
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(W.CDP).contexts[0]
    try:
        for y in (2024, 2025, 2026):
            I.set_year(c, y); L.YEAR = y
            sa = W.open_slip(c); sa.bring_to_front()
            sa.evaluate("() => { location.hash = location.hash.replace(/SABK\d{4}/, 'SABK0103'); }"); sa.wait_for_timeout(7000)
            L.cancel_cfg(sa); sa.get_by_text("기간", exact=True).first.click(); sa.wait_for_timeout(1500)
            rows = []
            for m in range(1, 13 if y < 2026 else datetime.date.today().month + 1):
                try:
                    r, _ = L.query(sa, m); rows += r
                except SystemExit as e:
                    print(y, m, "월", e); break
                sa.wait_for_timeout(2000)
            json.dump(rows, open(os.path.join(HERE, f"매입매출_{y}.json"), "w", encoding="utf-8"), ensure_ascii=False, default=str)
            print(y, "줄", len(rows), "열", sorted(rows[0].keys()) if rows else "")
    finally:
        I.set_year(c, datetime.date.today().year)

# 한국대학봉사회 매입매출전표 1~12월 목록을 파일로(읽기만) — 퇴거 정리 조사 2026-12-08
import sys, os, re, json, collections
sys.path.insert(0, r"C:\hometax-axtax")
from playwright.sync_api import sync_playwright
import wehago_research_salary_axtax as W, ilove_slip_axtax as L
sys.stdout.reconfigure(encoding="utf-8")
W.FIRM = "한국대학봉사회"; L.YEAR = 2026
OUTF = r"C:\hometax-axtax\debug_explore\채권채무코드\sabk0103_목록_한국대학봉사회_2026.json"
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(W.CDP).contexts[0]
    sa = W.open_slip(c); sa.bring_to_front()
    sa.evaluate("() => { location.hash = location.hash.replace(/SABK\d{4}/, 'SABK0103'); }"); sa.wait_for_timeout(7000)
    L.cancel_cfg(sa); sa.get_by_text("기간", exact=True).first.click(); sa.wait_for_timeout(1500)
    rows = []
    for m in range(1, 13):
        try:
            r, _ = L.query(sa, m); rows += r
        except SystemExit as e:
            print(m, "월", e); break
        sa.wait_for_timeout(2000)
    json.dump(rows, open(OUTF, "w", encoding="utf-8"), ensure_ascii=False)
    print("줄", len(rows))
    for k in ("퇴거", "퇴실", "정산", "환불", "보증금", "위약", "원상", "청소"):
        print(k, "품명", sum(k in str(x.get("nm_good") or "") for x in rows), "메모", sum(k in str(x.get("nm_memo") or "") for x in rows))

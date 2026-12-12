# 에이블투앤티포 매입매출전표(SABK0103) 월별 목록 → json. 읽기만. rental_tidy_axtax.read_slips 복사(시작 달 지정). 사용: python -I sabk0103_dump.py 6 11
import sys, os, json
sys.path.insert(0, r"C:\hometax-axtax")
sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
import wehago_research_salary_axtax as W
import ilove_slip_axtax as L
W.FIRM = "에이블투앤티포"; L.YEAR = 2026
a, b = map(int, sys.argv[1:3])
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(W.CDP).contexts[0]
    sa = W.open_slip(c)
    sa.evaluate("() => { location.hash = location.hash.replace(/SABK\\d{4}/, 'SABK0103'); }"); sa.wait_for_timeout(7000)
    if "SABK0103" not in sa.url:
        sys.exit("매입매출전표입력으로 못 옮김")
    L.cancel_cfg(sa)
    sa.get_by_text("기간", exact=True).first.click(); sa.wait_for_timeout(1500)
    rows = []
    for m in range(a, b + 1):
        r, _ = L.query(sa, m); rows += r; print(m, "월", len(r), "줄"); sa.wait_for_timeout(2000)
    json.dump(rows, open(os.path.join(os.path.dirname(os.path.abspath(__file__)), f"매입매출전표_{a:02d}-{b:02d}.json"), "w", encoding="utf-8"), ensure_ascii=False, default=str)
    W.open_slip(c)   # 일반전표로 되돌려 둠

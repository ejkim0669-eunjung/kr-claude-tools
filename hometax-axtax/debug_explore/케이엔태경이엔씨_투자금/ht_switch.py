# 홈택스 목록조회 '수임사업자전환' 창 열어 캡처(읽기만) — 2026-12-10
import sys, os
from playwright.sync_api import sync_playwright
sys.stdout.reconfigure(encoding="utf-8")
HERE = os.path.dirname(os.path.abspath(__file__))
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp("http://127.0.0.1:9333").contexts[0]
    pg = [x for x in c.pages if "hometax.go.kr" in x.url][-1]
    b = pg.get_by_text("수임사업자전환", exact=True).locator("visible=true")
    print("버튼", b.count()); b.first.click(); pg.wait_for_timeout(3000)
    pg.screenshot(path=os.path.join(HERE, "홈택스_전환창.png"))
    print([x.url[:60] for x in c.pages if "hometax" in x.url])

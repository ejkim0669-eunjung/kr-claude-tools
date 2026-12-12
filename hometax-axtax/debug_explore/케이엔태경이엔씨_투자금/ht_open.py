# 홈택스 첫 화면 '전자(세금)계산서 발급목록 조회' 카드 열기(조회 화면) 후 캡처 — 2026-12-10
import sys, os
from playwright.sync_api import sync_playwright
sys.stdout.reconfigure(encoding="utf-8")
HERE = os.path.dirname(os.path.abspath(__file__))
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp("http://127.0.0.1:9333").contexts[0]
    pg = [x for x in c.pages if "hometax.go.kr" in x.url][-1]
    pg.bring_to_front()
    card = pg.get_by_text("발급목록 조회").locator("visible=true")
    print("카드", card.count())
    card.first.click(); pg.wait_for_timeout(6000)
    pg.screenshot(path=os.path.join(HERE, "홈택스_목록.png"))
    print([x.url[:80] for x in c.pages if "hometax" in x.url])

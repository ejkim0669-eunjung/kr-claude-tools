# 수임사업자 전환: 상호 '케이엔태경' 조회(좌표, 창 캡처로 확인) — 2026-12-10
import sys, os
from playwright.sync_api import sync_playwright
HERE = os.path.dirname(os.path.abspath(__file__))
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp("http://127.0.0.1:9333").contexts[0]
    pg = [x for x in c.pages if "hometax.go.kr" in x.url][-1]
    print(pg.viewport_size)
    pg.mouse.click(650, 268); pg.keyboard.type("케이엔태경", delay=60); pg.wait_for_timeout(500)
    pg.mouse.click(1465, 268); pg.wait_for_timeout(3500)
    pg.screenshot(path=os.path.join(HERE, "홈택스_전환조회.png"))

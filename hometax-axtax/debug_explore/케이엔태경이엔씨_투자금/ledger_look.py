# 계정별원장(SABK0107) 탭 확인(읽기만) — 2026-12-10. 일반전표(SABK0102) 탭은 닫는다.
import sys, os
from playwright.sync_api import sync_playwright
sys.stdout.reconfigure(encoding="utf-8")
HERE = os.path.dirname(os.path.abspath(__file__))
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp("http://127.0.0.1:9333").contexts[0]
    for pg in c.pages:
        if "/account/SABK0102" in pg.url: pg.close()
    sa = [pg for pg in c.pages if "/account/SABK0107" in pg.url][0]
    sa.bring_to_front(); sa.wait_for_timeout(1500)
    sa.screenshot(path=os.path.join(HERE, "원장_첫화면.png"))

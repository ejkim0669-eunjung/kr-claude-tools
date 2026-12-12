# -*- coding: utf-8 -*-
"""조사용(읽기만): 도화기술 회계 SmartA → 분개장(SABK0113) 열기 → 사진 + 조회 조건 칸 모양."""
import sys, os
from playwright.sync_api import sync_playwright
HERE = os.path.dirname(os.path.abspath(__file__))
sys.stdout.reconfigure(encoding="utf-8")
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp("http://127.0.0.1:9333").contexts[0]
    tabs = [x for x in c.pages if "smarta" in x.url and "/account" in x.url and "도화기술" in x.locator("body").inner_text()[:3000]]
    assert len(tabs) == 1, len(tabs)
    sa = tabs[0]
    print(sa.url[:160])
    assert sa.url.count("SABK0102") == 1, sa.url
    sa.evaluate("() => { location.hash = location.hash.replace('SABK0102', 'SABK0113'); }"); sa.wait_for_timeout(7000)
    print(sa.url[:80])
    sa.screenshot(path=os.path.join(HERE, "gl_0113.png"))

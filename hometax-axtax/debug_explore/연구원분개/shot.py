# -*- coding: utf-8 -*-
"""조사용: 9333 크롬 탭 주소와 위하고 메인 화면 사진 (읽기만)."""
import sys, os
from playwright.sync_api import sync_playwright
sys.stdout.reconfigure(encoding="utf-8")
HERE = os.path.dirname(os.path.abspath(__file__))
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp("http://127.0.0.1:9333").contexts[0]
    for i, pg in enumerate(c.pages):
        print(i, pg.url[:100])
        if "wehago.com" in pg.url:
            pg.screenshot(path=os.path.join(HERE, f"tab{i}.png"))

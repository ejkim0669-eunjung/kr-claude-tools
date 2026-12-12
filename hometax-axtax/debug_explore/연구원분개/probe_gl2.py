# -*- coding: utf-8 -*-
"""조사용(읽기만): 열린 도화기술 회계 SmartA 탭에서 일반전표입력(SABK0102) 열기 → 사진 + sabk0102 응답 저장."""
import sys, os, json
from playwright.sync_api import sync_playwright
HERE = os.path.dirname(os.path.abspath(__file__))
sys.stdout.reconfigure(encoding="utf-8")
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp("http://127.0.0.1:9333").contexts[0]
    tabs = [x for x in c.pages if "smarta" in x.url and "/account" in x.url and "도화기술" in x.locator("body").inner_text()[:3000]]
    assert len(tabs) == 1, len(tabs)
    sa = tabs[0]
    got = []
    sa.on("response", lambda r: got.append(r) if "sabk0102" in r.url.lower() and r.request.method == "GET" else None)
    sa.locator("a#menu_2").first.click(); sa.wait_for_timeout(1000)
    sa.locator("a#SABK0102").filter(visible=True).first.click(); sa.wait_for_timeout(7000)
    sa.screenshot(path=os.path.join(HERE, "gl_0102.png"))
    out = []
    for r in got:
        try:
            out.append({"url": r.url, "json": r.json()})
        except Exception:
            out.append({"url": r.url})
        print(r.url[:200])
    json.dump(out, open(os.path.join(HERE, "sabk0102_open.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)

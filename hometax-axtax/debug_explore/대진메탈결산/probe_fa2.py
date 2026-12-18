# -*- coding: utf-8 -*-
"""조사(읽기만): 메뉴 검색 결과 argv[1] 클릭 → 새 탭/같은 탭, api 응답 주소, 조회 버튼 눌러 응답 json 저장"""
import sys, os, re, json
HERE = os.path.dirname(os.path.abspath(__file__)); sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
name = sys.argv[1]
with sync_playwright() as p:
    real = p.chromium.connect_over_cdp("http://127.0.0.1:9333").contexts[0]
    sa = [x for x in real.pages if "smarta.wehago.com/#/smarta/account" in x.url and "대진메탈" in x.locator("body").inner_text()[:3000]][0]
    log = []
    hook = lambda pg: pg.on("response", lambda r: log.append(r) if "api.wehago.com/smarta/" in r.url else None)
    hook(sa); real.on("page", hook)
    box = sa.get_by_placeholder("메뉴명").first
    box.fill(""); box.focus(); sa.keyboard.type(name, delay=60); sa.wait_for_timeout(2000)
    n0 = len(real.pages)
    sa.locator("li:visible").filter(has_text=re.compile(f"^\\s*{re.escape(name)}\\s*$")).last.click(); sa.wait_for_timeout(9000)
    pg = real.pages[-1] if len(real.pages) > n0 else sa
    print("새 탭" if pg != sa else "같은 탭", pg.url[:90])
    for b in pg.locator("button[class*=commonDialog][class*=__close]:visible").all(): b.click()
    print("창", pg.evaluate("()=>[...document.querySelectorAll('div')].filter(e=>e.offsetWidth&&/LUXConfirm|LUXAlert|dialog_data/i.test(e.className)).map(e=>e.innerText.slice(0,120))"))
    print("버튼", [b.inner_text().strip() for b in pg.locator("button:visible").all() if b.inner_text().strip()][:40])
    pg.screenshot(path=os.path.join(HERE, f"fa_{name}.png"))
    for r in log: print(r.request.method, r.status, re.sub(r"[?&]timestamp.*", "", r.url)[:120])

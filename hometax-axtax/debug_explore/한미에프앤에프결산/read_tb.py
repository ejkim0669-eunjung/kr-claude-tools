# -*- coding: utf-8 -*-
"""읽기만: 한미에프앤에프 합계잔액시산표(SACL0104) 조회 → 그리드 줄 → tb_2026.json (기간은 화면 기본)"""
import sys, os, re, json
HERE = os.path.dirname(os.path.abspath(__file__)); sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
with sync_playwright() as p:
    real = p.chromium.connect_over_cdp("http://127.0.0.1:9333").contexts[0]
    sa = [x for x in real.pages if "smarta.wehago.com/#/smarta/account" in x.url and "SAAS0107" not in x.url and "한미에프앤에프" in x.locator("body").inner_text()[:3000]][0]
    log = []
    sa.on("response", lambda r: log.append(r) if "api.wehago.com/smarta/sacl0104" in r.url else None)
    if re.search(r"/account/[A-Z]{4}\d{4}", sa.url):
        sa.evaluate("()=>{location.hash=location.hash.replace(/[A-Z]{4}\\d{4}/,'SACL0104')}")
    else:
        sa.locator("a#menu_5").first.click(); sa.wait_for_timeout(1500); sa.locator("a#SACL0104.text_link").first.click()
    sa.wait_for_timeout(7000)
    for b in sa.locator("button[class*=commonDialog][class*=__close]:visible").all(): b.click()
    sa.get_by_role("button", name="조회", exact=True).locator("visible=true").last.click(); sa.wait_for_timeout(6000)
    for r in log: print(r.request.method, r.status, re.sub(r"[?&]timestamp.*", "", r.url)[:140])
    acc = [r for r in log if "sacl0104/account/" in r.url]
    if len(acc) != 1: raise SystemExit(f"account 응답 {len(acc)}개")
    rows = acc[0].json()
    rows = rows.get("resultData", rows) if isinstance(rows, dict) else rows
    print("형태", type(rows).__name__, list(rows.keys())[:10] if isinstance(rows, dict) else len(rows))
    json.dump(rows, open(os.path.join(HERE, "tb_2026.json"), "w", encoding="utf-8"), ensure_ascii=False, default=str)

# -*- coding: utf-8 -*-
"""읽기만: 한미에프앤에프 고정자산관리대장(SAAS0107) 탭에서 조회 → 그리드 줄 → fa_2026.json, 칸 이름 출력"""
import sys, os, re, json
HERE = os.path.dirname(os.path.abspath(__file__)); sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
with sync_playwright() as p:
    real = p.chromium.connect_over_cdp("http://127.0.0.1:9333").contexts[0]
    t = [x for x in real.pages if "/account" in x.url and "한미에프앤에프" in x.locator("body").inner_text()[:3000]][:1]
    if len(t) != 1: raise SystemExit("한미에프앤에프 SmartA 탭 없음")
    if "SAAS0107" not in t[0].url:
        for b in t[0].locator("button[class*=commonDialog][class*=__close]:visible").all(): b.click()
        t[0].locator("a#menu_9").first.click(); t[0].wait_for_timeout(1500)
        t[0].locator("a#SAAS0107").first.click(); t[0].wait_for_timeout(7000)
    if "SAAS0107" not in t[0].url: raise SystemExit("관리대장으로 못 옮김 " + t[0].url[-60:])
    sa = t[0]; log = []
    sa.on("response", lambda r: log.append(r) if "api.wehago.com/smarta/saas" in r.url else None)
    sa.get_by_role("button", name="조회", exact=True).locator("visible=true").last.click(); sa.wait_for_timeout(6000)
    for r in log: print(r.request.method, r.status, re.sub(r"[?&]timestamp.*", "", r.url)[:120])
    rows = sa.evaluate("()=>Grids.getActiveGrid().getDataProvider().getJsonRows(0,-1)")
    cols = sa.evaluate("()=>Grids.getActiveGrid().getColumns().map(c=>[c.fieldName||c.name, (c.header&&c.header.text)||''])")
    print("줄", len(rows)); print("칸", cols)
    json.dump({"rows": rows, "cols": cols}, open(os.path.join(HERE, "fa_2026.json"), "w", encoding="utf-8"), ensure_ascii=False, default=str)
    sa.screenshot(path=os.path.join(HERE, "fa_after.png"))

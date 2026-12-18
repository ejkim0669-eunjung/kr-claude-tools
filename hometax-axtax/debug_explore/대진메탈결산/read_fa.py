# -*- coding: utf-8 -*-
"""읽기만: 열린 대진메탈 고정자산관리대장(SAAS0107) 탭에서 조회 → 그리드 줄 → fa_2026.json, 칸 이름 출력"""
import sys, os, re, json
HERE = os.path.dirname(os.path.abspath(__file__)); sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
with sync_playwright() as p:
    real = p.chromium.connect_over_cdp("http://127.0.0.1:9333").contexts[0]
    t = [x for x in real.pages if "SAAS0107" in x.url and "대진메탈" in x.locator("body").inner_text()[:3000]]
    if len(t) != 1: raise SystemExit(f"관리대장 탭 {len(t)}개")
    sa = t[0]; log = []
    sa.on("response", lambda r: log.append(r) if "api.wehago.com/smarta/saas" in r.url else None)
    sa.get_by_role("button", name="조회", exact=True).locator("visible=true").last.click(); sa.wait_for_timeout(6000)
    for r in log: print(r.request.method, r.status, re.sub(r"[?&]timestamp.*", "", r.url)[:120])
    rows = sa.evaluate("()=>Grids.getActiveGrid().getDataProvider().getJsonRows(0,-1)")
    cols = sa.evaluate("()=>Grids.getActiveGrid().getColumns().map(c=>[c.fieldName||c.name, (c.header&&c.header.text)||''])")
    print("줄", len(rows)); print("칸", cols)
    json.dump({"rows": rows, "cols": cols}, open(os.path.join(HERE, "fa_2026.json"), "w", encoding="utf-8"), ensure_ascii=False, default=str)
    sa.screenshot(path=os.path.join(HERE, "fa_after.png"))

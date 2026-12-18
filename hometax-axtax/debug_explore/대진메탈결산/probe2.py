# -*- coding: utf-8 -*-
"""조사(읽기만): 결산자료입력 9월까지 조회 → 매출원가 창 '확인'(빈 설정일 때만) 뒤 오는 응답 주소"""
import sys, os, re, json
HERE = os.path.dirname(os.path.abspath(__file__)); sys.path.insert(0, os.path.dirname(os.path.dirname(HERE))); sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
with sync_playwright() as p:
    real = p.chromium.connect_over_cdp("http://127.0.0.1:9333").contexts[0]
    sa = [x for x in real.pages if "smarta.wehago.com/#/smarta/account" in x.url and "대진메탈" in x.locator("body").inner_text()[:3000]][0]
    log = []
    sa.on("response", lambda r: log.append(r) if "api.wehago.com/smarta/" in r.url else None)
    dlg = lambda: sa.evaluate("()=>[...document.querySelectorAll('.dialog_data')].filter(e=>e.offsetWidth).length")
    for _ in range(3):
        if dlg():
            b = sa.locator(".dialog_data button.WSC_LUXButton:visible").first.bounding_box(); sa.mouse.click(b["x"]+b["width"]/2, b["y"]+b["height"]/2)
        sa.wait_for_timeout(1000)
    mon = [i for i in sa.locator("input:visible").all() if re.fullmatch(r"\d\d", i.input_value() or "")]
    mon[1].click(); sa.keyboard.press("Control+A"); sa.keyboard.type("09"); sa.keyboard.press("Tab"); sa.wait_for_timeout(800)
    print("기간", [m.input_value() for m in mon])
    for _ in range(3):
        if dlg():
            b = sa.locator(".dialog_data button.WSC_LUXButton:visible").first.bounding_box(); sa.mouse.click(b["x"]+b["width"]/2, b["y"]+b["height"]/2)
        sa.wait_for_timeout(1000)
    log.clear()
    sa.locator("button:visible", has_text="조회").first.click(); sa.wait_for_timeout(4000)
    cfg = [r for r in log if "common/wongacfg" in r.url and r.request.method == "GET"]
    print("wongacfg GET", len(cfg), [r.json() for r in cfg])
    if dlg() and cfg and all(r.json() == [] for r in cfg):
        btn = sa.locator(".dialog_data button.SAOverConfirm:visible", has_text="확인")
        print("확인 버튼", btn.count())
        b = btn.first.bounding_box(); log.clear()
        sa.mouse.click(b["x"]+b["width"]/2, b["y"]+b["height"]/2); sa.wait_for_timeout(8000)
        print("창 남음", dlg())
    for r in log: print(r.request.method, r.status, re.sub(r"&timestamp.*", "", r.url)[:130])
    rows = sa.evaluate("()=>{try{return Grids.getActiveGrid().getDataProvider().getJsonRows(0,-1)}catch(e){return String(e)}}")
    print("그리드", len(rows) if isinstance(rows, list) else rows)
    if isinstance(rows, list) and rows:
        json.dump([{k: r.get(k) for k in ("nm_item", "p0", "p1", "p2")} for r in rows], open(os.path.join(HERE, "grid_probe.json"), "w", encoding="utf-8"), ensure_ascii=False)

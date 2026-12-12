# -*- coding: utf-8 -*-
"""조사(읽기만): 열려 있는 SACL0101 탭에서 끝 월 칸을 N 으로 바꾸고 조회 → 응답 주소·그리드 첫 줄 확인. 사용: probe_sacl2.py 11"""
import sys, os, re
sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
N = int(sys.argv[1])
with sync_playwright() as p:
    ctx = p.chromium.connect_over_cdp("http://127.0.0.1:9333").contexts[0]
    sa = [pg for pg in ctx.pages if "SACL0101" in pg.url][-1]
    ins = sa.locator("input:visible").all()
    mon = [i for i in ins if re.fullmatch(r"\d\d", i.input_value() or "")]
    print("월 칸", [i.input_value() for i in mon])
    end = mon[1]
    end.click(); sa.keyboard.press("Control+A"); sa.keyboard.type(f"{N:02d}"); sa.keyboard.press("Tab"); sa.wait_for_timeout(800)
    print("바꾼 뒤", [i.input_value() for i in mon], sa.locator("div.WSC_LUXCustomSelectField:visible").all_inner_texts())
    got = []
    sa.on("response", lambda r: got.append(r.url.split("/smarta/")[1][:80]) if "/smarta/" in r.url else None)
    sa.locator("button:visible", has_text="조회").first.click(); sa.wait_for_timeout(5000)
    print("응답:", got)
    print("창:", [t[:200].replace("\n", " / ") for t in sa.locator(".WSC_LUXDialog:visible, .WSC_LUXDraggableDialog:visible").all_inner_texts()])
    rows = sa.evaluate("()=>Grids.getActiveGrid().getDataProvider().getJsonRows(0,-1)")
    print("줄", len(rows), "첫줄 결산금액 자리", len(str(int(rows[0]['p2'] or 0))))
    sa.screenshot(path=r"C:\Users\admin\AppData\Local\Temp\claude\s\550229113111\scratchpad\sacl_n.png")

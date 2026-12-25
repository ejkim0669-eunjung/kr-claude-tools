# -*- coding: utf-8 -*-
"""읽기만: 한 회사 메뉴 링크 목록 + 사업/기타/이자배당 1~12 조회 응답 저장. 사용: python -I probe.py 시트번호"""
import sys, os, json, re
sys.path.insert(0, r"C:\hometax-axtax")
import openpyxl
from playwright.sync_api import sync_playwright
from wehago_payroll_check_axtax import CDP, LIST
from wehago_paystmt_sheet_axtax import XLSX, norm, biz_of
import wehago_paystmt_close_axtax as P

sys.stdout.reconfigure(encoding="utf-8")
OUT = os.path.dirname(os.path.abspath(__file__))
k = int(sys.argv[1])
roster = [(norm(r[2]), re.sub(r"\D", "", str(r[3] or ""))) for r in openpyxl.load_workbook(LIST, data_only=True, read_only=True).active.iter_rows(min_row=2, values_only=True)]
ws = openpyxl.load_workbook(XLSX, data_only=True, read_only=True).worksheets[k - 1]
want = norm(ws.cell(3, 3).value); biz, _ = biz_of(ws, roster)
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(CDP).contexts[0]
    main = [x for x in c.pages if x.url.startswith("https://www.wehago.com/#/main")][0]
    sa, why = P.open_company(c, main, biz, want, "SWBU0111")
    if not sa: raise SystemExit(why)
    sa._got = []
    sa.on("response", lambda r: sa._got.append(r) if "/smarta/" in r.url else None)
    try:
        sa.go_back(); sa.wait_for_timeout(2500)
        links = {}
        for g in [e.get_attribute("id") for e in sa.locator("a[id^=menu_]").all()]:
            sa.locator(f"a#{g}").click(); sa.wait_for_timeout(1200)
            links[g] = [(e.get_attribute("id"), e.inner_text().strip()) for e in sa.locator("a.text_link:visible").all()]
        json.dump(links, open(os.path.join(OUT, "menu_links.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
        for scr in ("SWBU0111", "SWET0108", "SWET0105"):
            if P.go_screen(sa, scr, back=scr != "SWBU0111" or True): print(scr, "열기 실패"); continue
            rows = P.query_rows(sa, scr, 1, 12)
            part = P.QUERY[scr][0]
            r = next(x for x in reversed(sa._got) if part in x.url)
            json.dump(r.json(), open(os.path.join(OUT, f"{k:02d}_{scr}.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
            print(scr, len(rows), "줄 저장")
    finally:
        sa.close()

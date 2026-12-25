# -*- coding: utf-8 -*-
"""읽기만: 피티솔루션 자동전표처리 신용카드(SAAC0105)·현금영수증(SAAC0106) 2026 매입 건별(전표상태 전체) → 자동전표_카드.json·자동전표_현금.json. 전송·수정 안 함."""
import sys, os, re, json
HERE = os.path.dirname(os.path.abspath(__file__)); sys.path.insert(0, r"C:\hometax-axtax")
import wehago_research_salary_axtax as W, wehago_autoslip_send_axtax as au
from playwright.sync_api import sync_playwright
W.FIRM = "피티솔루션"
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(W.CDP).contexts[0]
    sc = W.open_slip(c)
    for menu, nm in (("SAAC0105", "카드"), ("SAAC0106", "현금")):
        sc.evaluate("m=>{location.hash=location.hash.replace(/[A-Z]{4}\\d{4}/,m)}", menu); sc.wait_for_timeout(7000)
        assert menu in sc.url, sc.url[:90]
        try: au.cc_prepare(sc, "매입", "0101")
        except Exception as e: print(nm, "조회 실패", str(e)[:200]); sc.screenshot(path=os.path.join(HERE, f"화면_{nm}.png")); continue
        rows = sc.evaluate("()=>{const g=Grids.getActiveGrid();return g?g.getDataProvider().getJsonRows(0,-1):null}")
        json.dump(rows, open(os.path.join(HERE, f"자동전표_{nm}.json"), "w", encoding="utf-8"), ensure_ascii=False, default=str)
        print(nm, len(rows or []), "줄 | 조건", " ".join(sc.locator(".fake_inputbox:visible").all_inner_texts()[:7]).replace("\n", " "))

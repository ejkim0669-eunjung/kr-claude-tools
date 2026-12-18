# -*- coding: utf-8 -*-
"""조사(읽기만): SmartA 메뉴 검색 '고정자산' → 목록 글자, 첫 결과 열어 api 응답 주소·그리드 칸 이름"""
import sys, os, re, json
HERE = os.path.dirname(os.path.abspath(__file__)); sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
with sync_playwright() as p:
    real = p.chromium.connect_over_cdp("http://127.0.0.1:9333").contexts[0]
    sa = [x for x in real.pages if "smarta.wehago.com/#/smarta/account" in x.url and "대진메탈" in x.locator("body").inner_text()[:3000]][0]
    box = sa.get_by_placeholder("메뉴명")
    print("검색칸", box.count())
    box.first.click(); box.first.fill("고정자산"); sa.wait_for_timeout(2000)
    items = sa.evaluate("()=>[...document.querySelectorAll('li,a,div')].filter(e=>e.offsetWidth&&e.children.length<3&&/고정자산|감가상각/.test(e.innerText)&&e.innerText.length<40).map(e=>e.tagName+':'+e.innerText.trim())")
    print("목록", list(dict.fromkeys(items))[:20])
    sa.screenshot(path=os.path.join(HERE, "fa_search.png"))

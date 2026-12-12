# 회계 메뉴 화면 id 목록 보기(읽기만) — 2026-12-10. 사이드바가 있는 일반전표 화면에서 본다.
import sys, json
sys.path.insert(0, r"C:\hometax-axtax")
from playwright.sync_api import sync_playwright
import wehago_research_salary_axtax as W
sys.stdout.reconfigure(encoding="utf-8")
W.FIRM = "케이엔태경이엔씨"
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(W.CDP).contexts[0]
    sa = W.open_slip(c)
    print(json.dumps(sa.evaluate("()=>[...document.querySelectorAll(\"*\")].filter(e=>e.children.length==0&&/계정별|원장/.test(e.textContent)).map(e=>[e.tagName,e.id,e.parentElement.outerHTML.slice(0,200)])"), ensure_ascii=False))

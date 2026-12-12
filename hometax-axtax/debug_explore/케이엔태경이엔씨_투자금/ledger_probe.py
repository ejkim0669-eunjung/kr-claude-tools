# SmartA 회계 메뉴에서 '원장' 화면 id 찾기(읽기만) — 2026-12-10
import sys, json
sys.path.insert(0, r"C:\hometax-axtax")
from playwright.sync_api import sync_playwright
import wehago_research_salary_axtax as W
sys.stdout.reconfigure(encoding="utf-8")
W.FIRM = "케이엔태경이엔씨"
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(W.CDP).contexts[0]
    sa, _ = W.firm_tab(c, "account")
    print(sa.url[:80])
    print(json.dumps(sa.evaluate("()=>[...document.querySelectorAll('a,li,span')].filter(e=>/원장/.test(e.textContent)&&e.textContent.length<20).map(e=>[e.tagName,e.id,e.className.toString().slice(0,30),e.textContent.trim()])"), ensure_ascii=False))

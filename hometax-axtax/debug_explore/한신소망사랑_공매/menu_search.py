# SmartA 메뉴 검색창에 글자 넣고 추천 목록만 읽기(누르지 않음) — 2026-12-10
import sys, os
sys.path.insert(0, r"C:\hometax-axtax")
from playwright.sync_api import sync_playwright
import wehago_research_salary_axtax as W
sys.stdout.reconfigure(encoding="utf-8")
W.FIRM = "한신소망사랑"
Q = sys.argv[1]
HERE = os.path.dirname(os.path.abspath(__file__))
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(W.CDP).contexts[0]
    sa, _ = W.firm_tab(c, "account"); sa.bring_to_front()
    box = sa.get_by_placeholder("메뉴명을 입력해주세요.(F10)")
    box.click(); box.fill(""); sa.keyboard.type(Q, delay=80); sa.wait_for_timeout(2000)
    sa.screenshot(path=os.path.join(HERE, "메뉴검색.png"))
    items = sa.evaluate("() => [...document.querySelectorAll('li, a')].filter(e => e.offsetParent && /부가|신고서/.test(e.textContent) && e.textContent.length < 60).map(e => [e.tagName, e.id, e.textContent.trim()])")
    for x in items: print(x)

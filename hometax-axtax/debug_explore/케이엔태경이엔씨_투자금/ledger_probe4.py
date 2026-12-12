# 머리의 메뉴 검색칸으로 '계정별원장' 화면 열기(읽기만) — 2026-12-10
import sys, os, re
sys.path.insert(0, r"C:\hometax-axtax")
from playwright.sync_api import sync_playwright
import wehago_research_salary_axtax as W
sys.stdout.reconfigure(encoding="utf-8")
W.FIRM = "케이엔태경이엔씨"
HERE = os.path.dirname(os.path.abspath(__file__))
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(W.CDP).contexts[0]
    sa, _ = W.firm_tab(c, "account"); sa.bring_to_front()
    box = sa.locator("input[placeholder*='메뉴명']:visible").first
    box.click(); box.fill(""); box.type("계정별원장", delay=80); sa.wait_for_timeout(2500)
    items = sa.locator("li:visible, a:visible", has_text=re.compile(r"^\s*계정별원장\s*$"))
    print("검색 결과", items.count(), [items.nth(i).inner_text() for i in range(items.count())])
    sa.screenshot(path=os.path.join(HERE, "메뉴검색.png"))
    if items.count() >= 1:
        items.last.click(); sa.wait_for_timeout(8000)
    for i in range(3): sa.wait_for_timeout(1000)
    print(sa.evaluate("()=>[...document.querySelectorAll('input:not([type=hidden])')].filter(e=>e.offsetParent).map(e=>[e.placeholder,e.value.slice(0,15)])"))
    print("hash", sa.evaluate("location.hash")[:60])
    sa.screenshot(path=os.path.join(HERE, "원장_첫화면.png"))

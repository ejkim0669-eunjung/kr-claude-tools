# '원장조회' 메뉴를 펼쳐 하위 화면 id 보기(읽기만) — 2026-12-10
import sys, json
sys.path.insert(0, r"C:\hometax-axtax")
from playwright.sync_api import sync_playwright
import wehago_research_salary_axtax as W
sys.stdout.reconfigure(encoding="utf-8")
W.FIRM = "케이엔태경이엔씨"
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(W.CDP).contexts[0]
    sa, _ = W.firm_tab(c, "account")
    sa.get_by_text("원장조회", exact=True).first.click(force=True); sa.wait_for_timeout(2000)
    li = sa.locator("li", has=sa.locator("a", has_text="원장조회")).first
    print(json.dumps(li.evaluate("e=>[...e.querySelectorAll('a')].map(a=>[a.id,a.textContent.trim()])"), ensure_ascii=False))
    print(json.dumps(sa.evaluate("()=>[...document.querySelectorAll('a[id^=SA],a[id^=S]')].map(a=>[a.id,a.textContent.trim()])"), ensure_ascii=False)[:3000])

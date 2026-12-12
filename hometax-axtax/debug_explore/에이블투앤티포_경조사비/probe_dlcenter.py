# 읽기: 위하고 다운로드센터를 새 탭으로 열어 '일반전표'·'엑셀' 들어간 항목 읽기
import sys, os
sys.path.insert(0, r"C:\hometax-axtax"); sys.stdout.reconfigure(encoding="utf-8")
import wehago_research_salary_axtax as W
from playwright.sync_api import sync_playwright
D = os.path.dirname(os.path.abspath(__file__))
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(W.CDP).contexts[0]
    pg = c.new_page(); pg.goto("https://www.wehago.com/#/common/downloadcenter"); pg.wait_for_timeout(6000)
    t = pg.evaluate("() => document.body.innerText")
    lines = [l.strip() for l in t.splitlines() if l.strip()]
    print(len(lines)); print("\n".join(lines[:150]))
    pg.screenshot(path=os.path.join(D, "5_다운로드센터.png"), full_page=True)

# 케이엔태경이엔씨 합계잔액시산표(SACL0104)를 아래로 내리며 캡처(읽기만) — 2026-12-10
import sys, os
sys.path.insert(0, r"C:\hometax-axtax")
from playwright.sync_api import sync_playwright
import wehago_research_salary_axtax as W
W.FIRM = "케이엔태경이엔씨"
HERE = os.path.dirname(os.path.abspath(__file__))
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(W.CDP).contexts[0]
    sa, _ = W.firm_tab(c, "account"); sa.bring_to_front()
    sa.evaluate("() => { location.hash = location.hash.replace(/S[A-Z]{3}\\d{4}/, 'SACL0104'); }"); sa.wait_for_timeout(7000)
    sa.get_by_text("조회", exact=True).locator("visible=true").first.click(); sa.wait_for_timeout(4000)
    for i in range(4):
        sa.screenshot(path=os.path.join(HERE, f"시산표_{i}.png"))
        sa.mouse.move(900, 650); sa.mouse.wheel(0, 450); sa.wait_for_timeout(1500)
    print("hash", sa.evaluate("location.hash"))

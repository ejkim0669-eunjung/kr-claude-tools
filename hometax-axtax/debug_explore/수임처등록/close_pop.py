"""소식 팝업 닫기(보이는 '닫기'만) 후 화면 캡처."""
import sys, time; sys.path.insert(0, r"C:\hometax-axtax")
from axtax_common import CDP, wehago_main
from playwright.sync_api import sync_playwright
with sync_playwright() as p:
    m = wehago_main(p.chromium.connect_over_cdp(CDP).contexts[0])
    loc = m.locator("text=닫기 >> visible=true")
    print("보이는 닫기", loc.count())
    if loc.count(): loc.last.click(timeout=5000); time.sleep(1.5)
    print("소식창 보임:", m.locator("text=WEHAGO 소식 >> visible=true").count())
    m.screenshot(path=r"debug_explore\수임처등록\main.png")

"""양식 아래쪽 보기 — 스크롤만."""
import sys, time; sys.path.insert(0, r"C:\hometax-axtax")
from axtax_common import CDP, wehago_main
from playwright.sync_api import sync_playwright
with sync_playwright() as p:
    m = wehago_main(p.chromium.connect_over_cdp(CDP).contexts[0])
    m.locator("text=대표자 주민번호 >> visible=true").first.scroll_into_view_if_needed(); time.sleep(0.5)
    m.mouse.move(950, 700); m.mouse.wheel(0, 1500); time.sleep(1)
    m.screenshot(path=r"debug_explore\수임처등록\new3.png")

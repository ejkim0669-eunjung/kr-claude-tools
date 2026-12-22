"""목록 '0.기장' 고르기 + 법인등록번호 비우기 + 주소검색 창 열어 캡처 — 생성 누르지 않음."""
import sys, time; sys.path.insert(0, r"C:\hometax-axtax")
from axtax_common import CDP, wehago_main
from playwright.sync_api import sync_playwright
with sync_playwright() as p:
    ctx = p.chromium.connect_over_cdp(CDP).contexts[0]; m = wehago_main(ctx)
    m.mouse.click(769, 326); time.sleep(0.6)              # 펼친 목록의 '0.기장' 줄(캡처 now.png 좌표)
    el = m.locator("input[placeholder^='법인등록번호를'] >> visible=true").first
    el.click(); el.press("Control+a"); el.press("Backspace"); time.sleep(0.4)
    n0 = len(ctx.pages)
    m.locator("button:has-text('주소검색') >> visible=true").first.click(timeout=5000); time.sleep(3)
    pg = ctx.pages[-1] if len(ctx.pages) > n0 else m
    print("새 창" if pg is not m else "같은 탭", pg.url[:90])
    pg.screenshot(path=r"debug_explore\수임처등록\addr1.png")

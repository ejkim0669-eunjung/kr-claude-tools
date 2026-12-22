"""'신규 회사로 생성' 누르고 입력 양식 칸 이름만 읽기 — 저장·확인 누르지 않음, 입력값 안 읽음."""
import sys, time; sys.path.insert(0, r"C:\hometax-axtax")
from axtax_common import CDP, wehago_main
from playwright.sync_api import sync_playwright
with sync_playwright() as p:
    ctx = p.chromium.connect_over_cdp(CDP).contexts[0]; m = wehago_main(ctx)
    n0 = len(ctx.pages)
    m.locator("button:has-text('신규 회사로 생성') >> visible=true").first.click(timeout=5000); time.sleep(4)
    pg = ctx.pages[-1] if len(ctx.pages) > n0 else m
    print("새 탭" if pg is not m else "같은 탭", pg.url[:100])
    pg.screenshot(path=r"debug_explore\수임처등록\new2.png", full_page=True)

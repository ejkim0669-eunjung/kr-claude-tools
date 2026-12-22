"""알림 '확인'(업종정보 입력 확인) 닫기 → 업종코드 칸 옆 아이콘으로 검색창 열어 캡처. 생성 누르지 않음."""
import sys, time; sys.path.insert(0, r"C:\hometax-axtax")
from axtax_common import CDP, wehago_main
from playwright.sync_api import sync_playwright
with sync_playwright() as p:
    ctx = p.chromium.connect_over_cdp(CDP).contexts[0]; m = wehago_main(ctx)
    d = m.locator(".dialog_wrap:has-text('업종정보 입력 확인') >> visible=true")
    if d.count(): d.first.locator("button:has-text('확인')").click(); time.sleep(0.8)
    box = m.locator("input[placeholder^='업종코드를'] >> visible=true")
    print("업종코드 칸", box.count())
    b = box.first.bounding_box()
    m.mouse.click(b["x"] + b["width"] + 8, b["y"] + b["height"]/2); time.sleep(2)   # 오른쪽 아이콘
    m.screenshot(path=r"debug_explore\수임처등록\code1.png")

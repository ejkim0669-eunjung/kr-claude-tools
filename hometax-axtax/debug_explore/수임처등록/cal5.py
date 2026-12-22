"""열린 달력: 캡처 좌표÷1.127(=CSS) 로 왼쪽 4 → 왼쪽 31 클릭, 누를 때마다 캡처. 확인은 누르지 않음."""
import sys, time; sys.path.insert(0, r"C:\hometax-axtax")
from axtax_common import CDP, wehago_main
from playwright.sync_api import sync_playwright
K = 1.127
with sync_playwright() as p:
    m = wehago_main(p.chromium.connect_over_cdp(CDP).contexts[0])
    h = m.locator("text='2026.12' >> visible=true").first.bounding_box()
    print("머리 CSS 중심", round(h["x"]+h["width"]/2), round(h["y"]+h["height"]/2), "기대", round(867/K), round(477/K))
    for n, (x, y) in (("4", (929, 545)), ("31", (898, 640))):
        m.mouse.click(x / K, y / K); time.sleep(0.7)
        m.screenshot(path=rf"debug_explore\수임처등록\cal5_{n}.png")

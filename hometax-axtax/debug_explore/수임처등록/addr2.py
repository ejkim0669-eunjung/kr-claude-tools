"""카카오 우편번호 프레임에 도로명 검색 → 결과 목록 캡처(아직 고르지 않음)."""
import sys, time; sys.path.insert(0, r"C:\hometax-axtax")
from axtax_common import CDP, wehago_main
from playwright.sync_api import sync_playwright
with sync_playwright() as p:
    m = wehago_main(p.chromium.connect_over_cdp(CDP).contexts[0])
    fr = [f for f in m.frames if "postcode" in f.url or "daum" in f.url or "kakao" in f.url]
    print([f.url[:70] for f in fr])
    tgt = None
    for f in fr:
        if f.locator("input >> visible=true").count(): tgt = f
    box = tgt.locator("input >> visible=true").first
    box.fill("화성시 우정읍 기아자동차로 701"); box.press("Enter"); time.sleep(3)
    m.screenshot(path=r"debug_explore\수임처등록\addr2.png")
    print(tgt.locator("body").inner_text()[:600])

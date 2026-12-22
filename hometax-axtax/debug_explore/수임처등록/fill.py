"""수임처 신규생성 양식 채우기 — '수임처 생성'·AI 수임등록 누르지 않음. 주소는 다음 단계."""
import sys, time; sys.path.insert(0, r"C:\hometax-axtax")
from axtax_common import CDP, wehago_main
from playwright.sync_api import sync_playwright
V = [("회사명을 입력하세요", "선앤선 주식회사"), ("대표자명을 입력하세요", "이남수"),
     ("사업자등록번호를 입력하세", "6118803751"), ("법인등록번호를 입력해주세요", "1301110134711"),
     ("업태를 입력하세요", "부동산업"), ("업종을 입력하세요", "부동산 투자 자문업")]
with sync_playwright() as p:
    m = wehago_main(p.chromium.connect_over_cdp(CDP).contexts[0])
    dlg = m.locator("text=수임처 신규생성 >> visible=true").first
    assert dlg.count(), "신규생성 창 없음"
    for ph, v in V:
        el = m.locator(f"input[placeholder^='{ph}'] >> visible=true")
        assert el.count() == 1, (ph, el.count())
        el.first.click(); el.first.fill(v); el.first.press("Tab"); time.sleep(0.4)
    print("기본 칸 채움")
    m.screenshot(path=r"debug_explore\수임처등록\fill1.png")

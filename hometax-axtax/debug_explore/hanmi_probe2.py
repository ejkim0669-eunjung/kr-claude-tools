"""[엣지] 한미식품 SmartA 열고 첫 화면 버튼·탭·카드 글씨 보기 (읽기만). 숫자 가림. 탭은 [keep] 이면 열어둠."""
import os, sys, re; sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from playwright.sync_api import sync_playwright
from axtax_common import CDP, wehago_main
TAG = sys.argv[1] if len(sys.argv) > 1 else "[엣지]"
keep = "keep" in sys.argv
mask = lambda t: re.sub(r"\d", "9", t)
with sync_playwright() as p:
    ctx = p.chromium.connect_over_cdp(CDP).contexts[0]
    m = wehago_main(ctx)
    box = m.get_by_placeholder("회사명, 사업자등록번호, 대표자명으로 검색하세요.")
    box.fill("한미식품"); box.press("Enter"); m.wait_for_timeout(3000)
    btns = m.locator("button.btn_quick:visible", has_text="회계")
    hit = [i for i in range(btns.count()) if btns.nth(i).locator("xpath=ancestor::li[1]").inner_text().strip().startswith(TAG)]
    print("맞는 줄", hit)
    if len(hit) != 1: sys.exit("하나가 아님 — 멈춤")
    with ctx.expect_page(timeout=20000) as np: btns.nth(hit[0]).click()
    sa = np.value; sa.wait_for_load_state("domcontentloaded"); sa.wait_for_timeout(8000)
    print("url", sa.url)
    print("cards", sa.locator("a.data_svc_card").count())
    for b in sa.locator("button:visible, a.tab:visible, li[role=tab]:visible").all()[:80]:
        t = b.inner_text().strip()
        if t: print("btn", mask(t)[:40], b.get_attribute("id"))
    if not keep: sa.close()

"""아이러브안과 SmartA 급여 열고 사이드바 메뉴 id·이름 덤프 (읽기만). 탭은 열어 둠."""
import os, sys; sys.path.insert(0, r"C:\hometax-axtax")
from playwright.sync_api import sync_playwright
from axtax_common import CDP, is_login, wehago_main
FIRM = "아이러브안과"
with sync_playwright() as p:
    ctx = p.chromium.connect_over_cdp(CDP).contexts[0]
    for x in ctx.pages:
        if "smarta.wehago.com" in x.url: x.close()
    main = wehago_main(ctx)
    box = main.get_by_placeholder("회사명, 사업자등록번호, 대표자명으로 검색하세요.")
    box.fill(FIRM); box.press("Enter"); main.wait_for_timeout(3000)
    for q in ("회계", "급여"):
        b = main.locator("button.btn_quick:visible", has_text=q)
        print(q, [b.nth(i).locator("xpath=ancestor::li[1] | ancestor::tr[1]").first.inner_text().replace("\n"," ")[:60] for i in range(b.count())])
    btns = main.locator("button.btn_quick:visible", has_text="급여")
    keep = [i for i in range(btns.count()) if "사용안함" not in btns.nth(i).locator("xpath=ancestor::li[1] | ancestor::tr[1]").first.inner_text()]
    if len(keep) != 1: raise SystemExit(f"본 회사 {len(keep)}곳")
    with ctx.expect_page(timeout=20000) as np: btns.nth(keep[0]).click()
    sa = np.value; sa.wait_for_load_state("domcontentloaded"); sa.wait_for_timeout(6000)
    if is_login(sa): raise SystemExit("로그인 화면")
    promo = sa.locator("button[class*=commonDialog][class*=__close]:visible")
    if promo.count(): promo.first.click(); sa.wait_for_timeout(800)
    for i in range(1, 20):
        mb = sa.locator(f"a#menu_{i}")
        if mb.count():
            mb.first.click(); sa.wait_for_timeout(1000)
            for a in sa.locator("a[id^=S]:visible").all():
                t = a.inner_text().strip().replace("\n", " ")
                if t and "새창" not in t: print(i, a.get_attribute("id"), t)
    print("URL", sa.url)

# -*- coding: utf-8 -*-
"""조사: 우드브릿지 SmartA menu_8 화면 하나 열고 응답 JSON·캡처 저장. 누르는 것은 메뉴·화면 링크뿐."""
import sys, os, re, json
sys.path.insert(0, r"C:\hometax-axtax")
sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
from wehago_payroll_check_axtax import CDP, is_login
from wehago_paystmt_sheet_axtax import card_norm
HERE = os.path.join(os.path.dirname(os.path.abspath(__file__)), "s0114")
FIRM = "우드브릿지인베스트먼트"; mid = sys.argv[1]
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(CDP).contexts[0]
    main = [pg for pg in c.pages if "wehago.com/#/main" in pg.url][0]
    if is_login(main): sys.exit("로그인 화면")
    box = main.get_by_placeholder("회사명, 사업자등록번호, 대표자명으로 검색하세요.")
    box.fill(FIRM); box.press("Enter"); main.wait_for_timeout(3000)
    cards = main.locator("div.divtbl_bx:visible").filter(has=main.locator("button.btn_quick", has_text="급여"))
    ok = [cards.nth(i) for i in range(cards.count())
          if card_norm(re.match(r"(.*?)\s*\d{3}-", re.sub(r"\s+", " ", cards.nth(i).inner_text())).group(1)) == FIRM]
    if len(ok) != 1: sys.exit(f"맞는 카드 {len(ok)}개")
    with c.expect_page(timeout=20000) as np:
        ok[0].locator("button.btn_quick", has_text="급여").click()
    sa = np.value; sa.wait_for_load_state("domcontentloaded"); sa.wait_for_timeout(6000)
    for b in sa.locator("button[class*=commonDialog][class*=__close]:visible").all(): b.click()
    got = []
    sa.on("response", lambda r: got.append(r) if "/smarta/" in r.url and "json" in (r.headers.get("content-type") or "") else None)
    sa.locator("a#menu_8").click(); sa.wait_for_timeout(1500)
    sa.locator(f"a#{mid}.text_link").click(); sa.wait_for_timeout(7000)
    for b in sa.locator("button[class*=commonDialog][class*=__close]:visible").all(): b.click()
    sa.screenshot(path=os.path.join(HERE, f"{mid}_처음.png"))
    for i, r in enumerate(got):
        try: body = r.json()
        except Exception: continue
        print(i, r.request.method, r.url.split("/smarta/")[1][:120])
        json.dump(body, open(os.path.join(HERE, f"{mid}_{i:02d}.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    print("조건:", sa.locator("span.fakeinput:visible").all_inner_texts()[:8])
    print("창:", [t[:200].replace(chr(10), " / ") for t in sa.locator(".WSC_LUXDialog:visible, .WSC_LUXDraggableDialog:visible").all_inner_texts()])
    if "keep" not in sys.argv: sa.close()

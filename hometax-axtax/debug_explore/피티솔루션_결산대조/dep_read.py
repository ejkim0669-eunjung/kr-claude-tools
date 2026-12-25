# -*- coding: utf-8 -*-
"""읽기만: 피티솔루션 고정자산관리대장(SAAS0107) 지금 값 + 12/31·9/30 일반전표 상각 줄 → 상각_다시읽기.json"""
import sys, os, json, re
sys.path.insert(0, r"C:\hometax-axtax"); sys.stdout.reconfigure(encoding="utf-8")
import wehago_autoslip_send_axtax as A, wehago_research_salary_axtax as W
from playwright.sync_api import sync_playwright
W.FIRM = FIRM = "피티솔루션"
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(W.CDP).contexts[0]; main = [x for x in c.pages if x.url.startswith("https://www.wehago.com/#/main")]; assert len(main) == 1
    sa = A.open_smarta(c, main[0], W.biz_no(), FIRM); tabs = [sa]
    try:
        assert FIRM in sa.locator("body").inner_text()[:3000]
        box = sa.get_by_placeholder(re.compile("메뉴명을 입력")); box.click(); box.fill("고정자산관리대장"); sa.wait_for_timeout(1500)
        with c.expect_page(timeout=20000) as np: sa.locator("a:visible,li:visible", has_text=re.compile(r"^\s*고정자산관리대장\s*$")).first.click()
        fa = np.value; tabs.append(fa); fa.wait_for_load_state("domcontentloaded"); fa.wait_for_timeout(8000); assert "SAAS0107" in fa.url and FIRM in fa.locator("body").inner_text()[:3000]
        for b in fa.locator("button[class*=commonDialog][class*=__close]:visible").all(): b.click()
        fa.get_by_role("button", name="조회", exact=True).locator("visible=true").last.click(); fa.wait_for_timeout(6000)
        rows = fa.evaluate("()=>Grids.getActiveGrid().getDataProvider().getJsonRows(0,-1)"); fa.screenshot(path="대장_지금.png")
        print("대장", len(rows), "조건", " ".join(fa.locator(".fake_inputbox:visible").all_inner_texts()[:8]).replace("\n", " "))
        fa.evaluate("()=>{location.hash=location.hash.replace('SAAS0107','SABK0102')}"); fa.wait_for_timeout(7000)
        gl = W.show_period(fa, "0901", "1231"); json.dump({"fa": rows, "gl": gl}, open("상각_다시읽기.json", "w", encoding="utf-8"), ensure_ascii=False, default=str); print("일반전표 9~12월", len(gl))
    finally:
        for t in tabs: t.close()

# -*- coding: utf-8 -*-
"""조사용(읽기만): 열린 도화기술 급여 SmartA 탭 → 급여자료입력(SWSA0101) 10월(23일)·11월(25일) 구분2 엑셀 내려받기 → 이 폴더.
조회·내려받기만 (dohwa_payroll_check 부품)."""
import sys, os, json
from playwright.sync_api import sync_playwright
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.dirname(os.path.dirname(HERE)))
from dohwa_payroll_check_axtax import nav, download_run, read_down
sys.stdout.reconfigure(encoding="utf-8")
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp("http://127.0.0.1:9333").contexts[0]
    tabs = [x for x in c.pages if "humanresource" in x.url and "도화기술" in x.locator("body").inner_text()[:3000]]
    if not tabs:   # 급여 SmartA 새로 열기 (열림이 20초 넘게 걸릴 수 있어 직접 기다림)
        from wehago_paystmt_sheet_axtax import is_login
        main = [x for x in c.pages if x.url.startswith("https://www.wehago.com/#/main")][0]
        assert not is_login(main)
        box = main.get_by_placeholder("회사명, 사업자등록번호, 대표자명으로 검색하세요.")
        box.fill("도화기술"); box.press("Enter"); main.wait_for_timeout(3000)
        btns = main.locator("button.btn_quick:visible", has_text="급여")
        assert btns.count() == 1, btns.count()
        with c.expect_page(timeout=90000) as np:
            btns.first.click()
        sa = np.value; sa.wait_for_load_state("domcontentloaded"); sa.wait_for_timeout(8000)
        assert "도화기술" in sa.locator("body").inner_text()[:3000]
    else:
        sa = tabs[0]
    out = {}
    if "/SWSA" not in sa.url and "/SWYM" not in sa.url:   # 메뉴 첫 화면이면 메뉴로 들어감 (nav 는 주소의 화면 ID 를 바꾸는 방식)
        sa.locator("a#menu_1").first.click(); sa.wait_for_timeout(1500)
        sa.locator("a#SWSA0106").first.click(); sa.wait_for_timeout(6000)
    for m, day in ((10, 23), (11, 25)):
        nav(sa, "SWSA0101")
        f, _ = download_run(sa, 2026, m, day, "2", HERE)
        dst = os.path.join(HERE, f"급여_{m}월{os.path.splitext(f)[1]}")
        os.replace(f, dst)
        out[m] = read_down(dst)
        print(m, "월 사람", len(out[m]), "항목", sorted({k for v in out[m].values() for k in v if not k.startswith("_")}))
    json.dump(out, open(os.path.join(HERE, "급여_10_11.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)

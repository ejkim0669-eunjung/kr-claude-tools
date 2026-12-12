# -*- coding: utf-8 -*-
"""조사용(읽기만): 명단 N번 SWSM0301 '예수금 내역' 탭 → 사업장·조회연월 넣고 조회 → 응답 저장. 수집하기·급여자료로 반영하기 안 누름."""
import sys, os, re, json
sys.path.insert(0, r"C:\hometax-axtax")
import wehago_notice_axtax as wn
from playwright.sync_api import sync_playwright

row, ym = int(sys.argv[1]), sys.argv[2]
y, m = map(int, ym.split("-"))
OUT = os.path.dirname(os.path.abspath(__file__))
idx, name, biz = wn.load_targets({row})[0]
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(wn.CDP).contexts[0]
    main = [x for x in c.pages if x.url.startswith("https://www.wehago.com/#/main")][0]
    box = main.get_by_placeholder("회사명, 사업자등록번호, 대표자명으로 검색하세요.")
    box.fill(biz); box.press("Enter"); main.wait_for_timeout(3000)
    with c.expect_page(timeout=20000) as np:
        main.locator("button.btn_quick:visible", has_text="급여").click()
    sa = np.value
    got = []
    sa.on("response", lambda r: got.append(r) if "swsm0301" in r.url.lower() else None)
    try:
        sa.wait_for_load_state("domcontentloaded"); sa.wait_for_timeout(6000)
        assert not wn.is_login(sa)
        for b in sa.locator("button[class*=commonDialog][class*=__close]:visible").all():
            b.click()
        sa.locator("a#menu_6").click(); sa.wait_for_timeout(1500)
        sa.locator("a#SWSM0301.text_link").click(); sa.wait_for_timeout(6000)
        dl = sa.locator("div._isDialog.WSC_LUXDialog:visible")
        sa.get_by_text("예수금 내역", exact=True).first.click(); sa.wait_for_timeout(3000)
        print("창1:", dl.all_inner_texts())
        sa.locator("div.LS_ngh_input2:visible", has_text="사업장").locator("button.WSC_LUXButton").first.click()
        sa.wait_for_timeout(2500)
        sa.get_by_role("button", name="확인(enter)").click(); sa.wait_for_timeout(3000)
        print("창2:", dl.all_inner_texts())
        cal = sa.locator("div.fakebutton:visible", has_text="달력 열기")
        print("달력 버튼", cal.count())
        html = sa.evaluate("""() => { const l=[...document.querySelectorAll('*')].filter(e=>e.offsetParent && e.children.length===0 && e.textContent.trim()==='조회연월')[0];
            let p=l; for(let k=0;k<3;k++) p=p.parentElement; return p.outerHTML; }""")
        open(os.path.join(OUT, "yesu_cond.html"), "w", encoding="utf-8").write(html)
        print("html", len(html))
        cal.nth(0).click(); sa.wait_for_timeout(1500)
        mb = sa.locator("button:visible", has_text=re.compile(rf"^{m}월$"))
        print("달 버튼", mb.count())
        mb.nth(0).click(); sa.wait_for_timeout(500); mb.nth(1).click(); sa.wait_for_timeout(500)
        sa.locator("button:visible", has_text=re.compile("^확인$")).last.click(); sa.wait_for_timeout(1500)
        print("칸:", [t.strip() for t in sa.locator("span.fakeinput:visible, input:visible").evaluate_all("es => es.map(e => e.value ?? e.textContent)")][:12])
        sa.screenshot(path=os.path.join(OUT, f"yesu_row{row}_{ym}_before.png"))
        got.clear()
        sa.locator("button:visible", has_text=re.compile("^조회$")).last.click(); sa.wait_for_timeout(6000)
        print("창3:", dl.all_inner_texts())
        sa.screenshot(path=os.path.join(OUT, f"yesu_row{row}_{ym}.png"))
        for i, r in enumerate(got):
            try:
                j = r.json()
            except Exception:
                continue
            json.dump(j, open(os.path.join(OUT, f"yesu_row{row}_{ym}_{i}.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
            v = j.get("data", j) if isinstance(j, dict) else j
            print(i, r.url.split("?")[0][-40:], r.url.split("?")[1][:250] if "?" in r.url else "",
                  type(j).__name__, list(j.keys()) if isinstance(j, dict) else len(j))
    finally:
        sa.close()

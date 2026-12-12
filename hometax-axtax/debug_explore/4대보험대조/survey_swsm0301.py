# -*- coding: utf-8 -*-
"""조사용(읽기만): 명단 N번 회사 SWSM0301 열고 YYYY-MM '조회' 1번 → 응답 JSON 저장, 칸 이름·건수만 출력. 수집하기는 안 누름."""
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
    main.bring_to_front()
    box = main.get_by_placeholder("회사명, 사업자등록번호, 대표자명으로 검색하세요.")
    box.fill(biz); box.press("Enter"); main.wait_for_timeout(3000)
    btn = main.locator("button.btn_quick:visible", has_text="급여")
    assert btn.count() == 1, f"급여 버튼 {btn.count()}"
    with c.expect_page(timeout=20000) as np:
        btn.click()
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
        sa.locator("div.LS_ngh_input2", has_text="사업장코드").locator("button.WSC_LUXButton").first.click()
        sa.wait_for_timeout(2500)
        sa.get_by_role("button", name="확인(enter)").click(); sa.wait_for_timeout(4000)
        sa.locator("div.fakebutton", has_text="달력 열기").first.click(); sa.wait_for_timeout(1000)
        sa.locator("td.date_day button:visible", has_text=re.compile(rf"^{m}월$")).click(); sa.wait_for_timeout(3000)
        dl = sa.locator("div._isDialog.WSC_LUXDialog:visible")
        print("창:", [t.replace("\n", " / ")[:200] for t in dl.all_inner_texts()])
        sa.screenshot(path=os.path.join(OUT, f"row{row}_{ym}_dialog.png"))
        if dl.count():
            print("버튼:", dl.locator("button:visible").all_inner_texts())
            raise SystemExit("창이 있어 멈춤")
        got.clear()
        sa.get_by_role("button", name="조회", exact=True).click(); sa.wait_for_timeout(6000)
        sa.screenshot(path=os.path.join(OUT, f"row{row}_{ym}.png"))
        for tab in sys.argv[3:]:   # 다른 탭: 탭 누르고 조회 → 응답·캡처
            got.clear()
            sa.get_by_text(tab, exact=True).first.click(); sa.wait_for_timeout(4000)
            dl = sa.locator("div._isDialog.WSC_LUXDialog:visible")
            print(tab, "창:", [t.replace("\n", " / ")[:200] for t in dl.all_inner_texts()])
            if dl.count():
                dl.get_by_role("button", name="확인").first.click(); sa.wait_for_timeout(1000)
            sa.screenshot(path=os.path.join(OUT, f"row{row}_{ym}_{tab}_before.png"))
            print(tab, "버튼:", [b.strip() for b in sa.locator("button:visible").all_inner_texts() if b.strip()][:40])
            b = sa.locator("button:visible", has_text=re.compile("^조회$"))
            print(tab, "조회 버튼 수", b.count())
            if b.count():
                b.last.click(); sa.wait_for_timeout(6000)
            sa.screenshot(path=os.path.join(OUT, f"row{row}_{ym}_{tab}.png"))
            for i, r in enumerate(got):
                try:
                    j = r.json()
                except Exception:
                    continue
                json.dump(j, open(os.path.join(OUT, f"row{row}_{ym}_{tab}_{i}.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
                print(tab, i, r.url.split("?")[0][-50:], r.url.split("?")[1][:300] if "?" in r.url else "")
        got.clear()
        tabs = [t.strip() for t in sa.locator("[role=tab]:visible, .WSC_LUXTab li:visible").all_inner_texts()]
        print("탭:", tabs)
        for i, r in enumerate(got):
            try:
                j = r.json()
            except Exception:
                continue
            json.dump(j, open(os.path.join(OUT, f"row{row}_{ym}_{i}.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
            def shape(v):
                if isinstance(v, list):
                    return f"list[{len(v)}] keys={sorted(v[0].keys()) if v and isinstance(v[0], dict) else ''}"
                if isinstance(v, dict):
                    return {k: shape(x) for k, x in v.items()}
                return type(v).__name__
            print(i, r.request.method, r.url.split("?")[0][-60:], shape(j))
    finally:
        sa.close()

"""[태그] 한미식품 SmartA 열고 메뉴ID 화면에서 기간 0101~ 조회 → JSON 응답 구조(키·줄수, 숫자 가림) 보기. 읽기만.
인자: 태그 메뉴ID(SAAC0110|SAAC0108) 그림파일"""
import os, sys, re, json; sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from playwright.sync_api import sync_playwright
from axtax_common import CDP, wehago_main
tag, mid, shot = sys.argv[1:4]
mask = lambda t: re.sub(r"\d", "9", str(t))
got = []
with sync_playwright() as p:
    ctx = p.chromium.connect_over_cdp(CDP).contexts[0]
    m = wehago_main(ctx)
    box = m.get_by_placeholder("회사명, 사업자등록번호, 대표자명으로 검색하세요.")
    box.fill("한미식품"); box.press("Enter"); m.wait_for_timeout(3000)
    btns = m.locator("button.btn_quick:visible", has_text="회계")
    hit = [i for i in range(btns.count()) if btns.nth(i).locator("xpath=ancestor::li[1]").inner_text().strip().startswith(tag)]
    if len(hit) != 1: sys.exit(f"맞는 줄 {hit} — 멈춤")
    with ctx.expect_page(timeout=20000) as np: btns.nth(hit[0]).click()
    sa = np.value
    try:
        sa.wait_for_load_state("domcontentloaded"); sa.wait_for_timeout(8000)
        sa.on("response", lambda r: got.append(r) if r.request.resource_type in ("xhr", "fetch") else None)
        sa.get_by_text(mid, exact=True).first.click(); sa.wait_for_timeout(6000)  # mid = 메뉴 글씨(전체메뉴 첫 화면)
        print(sa.url.split("?")[0])
        dp = sa.locator(".WSC_LUXPeriodDatePicker:visible .WSC_LUXDatePicker").first.locator("span[tabindex]")
        dp.nth(1).click(); sa.wait_for_timeout(300)  # 월 칸부터 MMDD (연도는 그대로)
        sa.keyboard.type(sys.argv[4] if len(sys.argv) > 4 else "0101", delay=80); sa.keyboard.press("Enter"); sa.wait_for_timeout(800)
        print("기간", sa.locator(".WSC_LUXPeriodDatePicker:visible").first.inner_text().replace("\n", " "))
        c = sa.get_by_role("button", name="확인", exact=True).locator("visible=true")
        if c.count(): c.first.click(); sa.wait_for_timeout(500)
        got.clear()
        sa.get_by_role("button", name="조회", exact=True).locator("visible=true").first.click(); sa.wait_for_timeout(6000)
        for r in got:
            print("RESP", r.url.split("?")[0][-80:], r.headers.get("content-type"))
            try: j = r.json()
            except Exception: continue
            s = json.dumps(j, ensure_ascii=False)
            print("URL", r.url.split("?")[0][-70:], "len", len(s))
            d0 = j.get("data") if isinstance(j, dict) else j
            if isinstance(d0, dict): print("  dict keys", list(d0)[:40]); d0 = next((v for v in d0.values() if isinstance(v, list)), [])
            if isinstance(d0, list) and d0: print("  rows", len(d0), "keys", list(d0[0])); print("  첫줄(건수)", d0[0] if "top_select" in r.url else "")
            print("  ", mask(s[:500]))
        sa.screenshot(path=shot, timeout=15000)
    finally:
        sa.close()

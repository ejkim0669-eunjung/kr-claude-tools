# -*- coding: utf-8 -*-
"""조사용(2026-12-06): 도화구조 급여자료입력 귀속 2026.10 조회 → 기능 > 엑셀 내려받기 → 이 폴더에 저장.
위하고에 쓰는 동작 없음(달력·지급일 고르기·조회·내려받기만, Esc 금지)."""
import sys, os
sys.path.insert(0, r"C:\hometax-axtax")
sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
from wehago_paystmt_sheet_axtax import open_screen, paydays
from wehago_payroll_check_axtax import CDP

FIRM = sys.argv[1] if len(sys.argv) > 1 else "도화구조"   # 회사 위하고 카드명
OUT = os.path.dirname(os.path.abspath(__file__))
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(CDP).contexts[0]
    main = [pg for pg in c.pages if "wehago.com/#/main" in pg.url][0]
    sa, why = open_screen(c, main, sys.argv[2] if len(sys.argv) > 2 else FIRM, FIRM)   # argv2 = 검색어(사업자번호)
    if not sa:
        sys.exit(why)
    try:
        d, days = paydays(sa, 2026, 10)
        if d is None:
            sys.exit(days)
        print("지급일 목록:", [(str(x["dt_pay"]), x.get("num")) for x in days])
        # 양식 본보기용이라 인원 가장 많은 줄 하나만 (10/23 이 37명·3명 두 줄)
        i = max(range(len(days)), key=lambda k: int(days[k].get("num") or 0))
        dpr = sa.evaluate("devicePixelRatio")
        box = d.locator("canvas").first.bounding_box()
        sa.mouse.click(box["x"] + 60, box["y"] + (35 + 35 * (i + 0.5)) / dpr); sa.wait_for_timeout(500)
        d.locator("button.SAOverConfirm", has_text="확인").click(); sa.wait_for_timeout(2500)
        with sa.expect_response(lambda r: "/swsa0101/pay/" in r.url, timeout=20000) as rr:
            sa.get_by_role("button", name="조회", exact=True).click()
        sa.wait_for_timeout(2000)
        got = {str(x.get("dt_pay")) for x in rr.value.json().get("data_1", [])}
        print("조회된 지급일:", got, "사원 줄 수:", len(rr.value.json().get("data_1", [])))
        sa.screenshot(path=os.path.join(OUT, "10월_조회.png"))
        sa.locator("button#collect").click(); sa.wait_for_timeout(1200)
        with sa.expect_download(timeout=30000) as dl:
            sa.locator("li", has_text="엑셀 내려받기").last.click()
        dst = os.path.join(OUT, FIRM + "_급여자료_2026-10_내려받기" + os.path.splitext(dl.value.suggested_filename)[1])
        dl.value.save_as(dst)
        print("저장:", dst, os.path.getsize(dst))
    finally:
        sa.screenshot(path=os.path.join(OUT, "끝화면.png"))
        sa.close()

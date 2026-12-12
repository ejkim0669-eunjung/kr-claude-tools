# 에이블투앤티포(복사본) 사업소득자료입력(SWBU0102) 지급월별 조회만 → json·사진 (2026-12-10). 사용: python -I swbu0102_read.py 9 10 11
import sys, os, json
sys.path.insert(0, r"C:\hometax-axtax")
sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
from wehago_payroll_check_axtax import CDP
from wehago_paystmt_sheet_axtax import open_screen
import dohwa_payroll_check_axtax as dc
HERE = os.path.dirname(os.path.abspath(__file__))
dc.MARK.setdefault("SWBU0102", "사업소득자료입력"); dc.MARK.setdefault("SWBU0101", "사업소득자등록")
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(CDP).contexts[0]
    main = [pg for pg in c.pages if "wehago.com/#/main" in pg.url][0]
    sa, why = open_screen(c, main, "에이블투앤티포", "에이블투앤티포")
    if not sa: sys.exit(why)
    try:
        got = []
        sa.on("response", lambda r: got.append(r) if "swbu0101" in r.url else None)
        dc.nav(sa, "SWBU0101"); sa.wait_for_timeout(3000)
        for i, r in enumerate(got):
            try: j = r.json()
            except Exception: continue
            json.dump(j, open(os.path.join(HERE, f"SWBU0101_resp{i}.json"), "w", encoding="utf-8"), ensure_ascii=False)
            print("SWBU0101", r.url.split("?")[0][-50:], len(json.dumps(j)))
        dc.nav(sa, "SWBU0102")
        for m in map(int, sys.argv[1:]):
            sa.locator("div.fakebutton", has_text="달력 열기").first.click(); sa.wait_for_timeout(1000)
            sa.locator("td.date_day button:visible", has_text=f"{m}월").filter(has_text=__import__("re").compile(rf"^{m}월$")).click(); sa.wait_for_timeout(2000)
            for b in sa.locator(".WSC_LUXDialog:visible button, .WSC_LUXDraggableDialog:visible button").filter(has_text="확").all(): b.click()
            with sa.expect_response(lambda r: "swbu0102" in r.url and r.request.method in ("GET", "POST") and "func" not in r.url, timeout=15000) as rr:
                sa.get_by_role("button", name="조회", exact=True).click()
            sa.wait_for_timeout(2500)
            j = rr.value.json()
            json.dump(j, open(os.path.join(HERE, f"SWBU0102_{m:02d}.json"), "w", encoding="utf-8"), ensure_ascii=False)
            sa.screenshot(path=os.path.join(HERE, f"SWBU0102_{m:02d}월.png"))
            print(m, "월 조건:", sa.locator("span.fakeinput:visible").all_inner_texts()[:2], rr.value.url.split("?")[0][-50:], len(json.dumps(j)))
    finally:
        sa.close()

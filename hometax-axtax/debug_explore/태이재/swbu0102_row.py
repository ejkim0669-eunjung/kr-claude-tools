# SWBU0102 지급월 조회 뒤 왼쪽 첫 줄 눌러 소득지급내역 응답 보기 (읽기만). 사용: python -I swbu0102_row.py 10
import sys, os, json, re
sys.path.insert(0, r"C:\hometax-axtax")
sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
from wehago_payroll_check_axtax import CDP
from wehago_paystmt_sheet_axtax import open_screen
import dohwa_payroll_check_axtax as dc
HERE = os.path.dirname(os.path.abspath(__file__))
dc.MARK.setdefault("SWBU0102", "사업소득자료입력")
m = int(sys.argv[1])
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(CDP).contexts[0]
    main = [pg for pg in c.pages if "wehago.com/#/main" in pg.url][0]
    sa, why = open_screen(c, main, "태이재", "태이재")
    if not sa: sys.exit(why)
    try:
        dc.nav(sa, "SWBU0102")
        sa.locator("div.fakebutton", has_text="달력 열기").first.click(); sa.wait_for_timeout(1000)
        sa.locator("td.date_day button:visible").filter(has_text=re.compile(rf"^{m}월$")).click(); sa.wait_for_timeout(2000)
        got = []
        sa.on("response", lambda r: got.append(r) if "swbu0102" in r.url else None)
        sa.get_by_role("button", name="조회", exact=True).click(); sa.wait_for_timeout(3000)
        dpr = sa.evaluate("devicePixelRatio")
        sa.mouse.click(230 / dpr, 318 / dpr); sa.wait_for_timeout(3000)
        sa.screenshot(path=os.path.join(HERE, f"SWBU0102_{m:02d}_첫줄.png"))
        for i, r in enumerate(got):
            try: j = r.json()
            except Exception: continue
            fn = os.path.join(HERE, f"SWBU0102_{m:02d}_r{i}.json"); json.dump(j, open(fn, "w", encoding="utf-8"), ensure_ascii=False)
            print(r.request.method, r.url.split("?")[0][-40:], "?" + r.url.split("?")[1][:200] if "?" in r.url else "", os.path.basename(fn))
    finally:
        sa.close()

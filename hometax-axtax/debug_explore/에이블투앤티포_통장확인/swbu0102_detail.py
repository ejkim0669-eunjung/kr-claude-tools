# 에이블투앤티포 사업소득자료입력(SWBU0102) 지급월별 사람마다 상세(귀속·지급일·지급총액·세금) → json. 읽기만.
# 태이재 swbu0102_verify.py 의 줄 돌기 부분 복사. 사용: python -I swbu0102_detail.py 7 11
import sys, os, re, json
sys.path.insert(0, r"C:\hometax-axtax")
sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
from wehago_payroll_check_axtax import CDP
from wehago_paystmt_sheet_axtax import open_screen
import dohwa_payroll_check_axtax as dc
HERE = os.path.dirname(os.path.abspath(__file__))
dc.MARK.setdefault("SWBU0102", "사업소득자료입력")
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(CDP).contexts[0]
    main = [pg for pg in c.pages if "wehago.com/#/main" in pg.url][0]
    sa, why = open_screen(c, main, "에이블투앤티포", "에이블투앤티포")
    if not sa: sys.exit(why)
    try:
        dc.nav(sa, "SWBU0102"); sa.wait_for_timeout(2000)
        for m in map(int, sys.argv[1:]):
            sa.locator("div.fakebutton", has_text="달력 열기").first.click(); sa.wait_for_timeout(1000)
            sa.locator("td.date_day button:visible").filter(has_text=re.compile(rf"^{m}월$")).click(); sa.wait_for_timeout(2000)
            with sa.expect_response(lambda r: "swbu0102/left1" in r.url, timeout=15000) as rr:
                sa.get_by_role("button", name="조회", exact=True).click()
            sa.wait_for_timeout(2500)
            left = rr.value.json()["left"]
            dpr = sa.evaluate("devicePixelRatio")
            got = {}
            def step(act):
                try:
                    with sa.expect_response(lambda r: "swbu0102/sub/detail" in r.url, timeout=5000) as dr:
                        act()
                except Exception:
                    return False
                sa.wait_for_timeout(500)
                got[re.search(r"cd_buemp=(\d+)", dr.value.url).group(1)] = dr.value.json().get("right_down", [])
                return True
            step(lambda: sa.mouse.click(230 / dpr, 318 / dpr))
            for _ in range(len(left) + 2):
                if not step(lambda: sa.keyboard.press("ArrowUp")): break
            for _ in range(len(left) + 2):
                if len(got) == len(left) or not step(lambda: sa.keyboard.press("ArrowDown")): break
            out = [dict(code=r["cd_buemp"], name=r["nm_krname"], det=got.get(r["cd_buemp"])) for r in left]
            json.dump(out, open(os.path.join(HERE, f"SWBU0102_{m:02d}_상세.json"), "w", encoding="utf-8"), ensure_ascii=False)
            print(f"{m}월: {len(left)}명, 상세 {len(got)}명")
            sa.wait_for_timeout(2000)
    finally:
        sa.close()

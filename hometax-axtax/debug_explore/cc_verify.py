# 카드·현금 화면을 열고 구분=인자, 시작일=인자로 조회해 상태·유형만 센다(누르는 것: 확인 창·조회·구분 선택뿐).
import sys, re, collections; sys.path.insert(0, r"C:\hometax-axtax")
import wehago_autoslip_send_axtax as w
from playwright.sync_api import sync_playwright
row, item, side, mmdd = int(sys.argv[1]), sys.argv[2], sys.argv[3], sys.argv[4]
t = w.load_targets({row})[0]
with sync_playwright() as p:
    ctx = p.chromium.connect_over_cdp(w.CDP).contexts[0]
    m = [x for x in ctx.pages if x.url.startswith("https://www.wehago.com/#/main")][0]
    sa = w.open_smarta(ctx, m, t[3], t[2]); w.survey(sa)
    try:
        el = sa.locator("a.data_svc_card")
        k = [k for k, s in enumerate(el.all_inner_texts()) if w.parse_card(s)[:2] == (item, side)][0]
        with ctx.expect_page(timeout=20000) as np: el.nth(k).click()
        sc = np.value; sc.wait_for_load_state("domcontentloaded"); sc.wait_for_timeout(6000)
        def close_nodata():
            if sc.locator("div.WSC_LUXDialog:visible").count(): w.click_dialog(sc, r"^\s*확인\s*$")
        close_nodata()
        g = sc.locator("div.bx_slice", has=sc.locator("strong.inquiry_tit", has_text=re.compile(r"^구분$"))).locator(".fake_inputbox").first
        g.click(); sc.wait_for_timeout(400); sc.keyboard.type("2"); sc.keyboard.press("Enter"); sc.wait_for_timeout(1500)
        close_nodata()
        print("구분 글", g.inner_text().strip())
        w.set_start(sc, mmdd)
        sc.locator("button:visible", has_text=re.compile(r"^\s*조회\s*$")).first.click(); sc.wait_for_timeout(5000)
        close_nodata()
        st = sc.locator("div.bx_slice", has=sc.locator("strong.inquiry_tit", has_text="전표상태")).first.inner_text().replace("\n", " ")
        sc.locator("#GRID_TOP").click(position={"x": 300, "y": 50}); sc.wait_for_timeout(400)
        rr = sc.evaluate(w.CC_ROWS) or []
        print("전표상태칸", st[:40], "| 줄", len(rr), "상태", collections.Counter(r["st"] for r in rr), "유형", collections.Counter(r["mth"] for r in rr))
        print("일자 범위", min((r["da"] for r in rr), default=""), max((r["da"] for r in rr), default=""))
        sc.locator("div.bx_slice", has=sc.locator("strong.inquiry_tit", has_text="전표상태")).first.locator(".fake_inputbox, [class*=select]").first.click(); sc.wait_for_timeout(1000)
        sc.get_by_text("전표확정", exact=True).last.click(); sc.wait_for_timeout(400)
        sc.locator("button:visible", has_text=re.compile(r"^\s*확인\s*$")).last.click(); sc.wait_for_timeout(800)
        sc.locator("button:visible", has_text=re.compile(r"^\s*조회\s*$")).first.click(); sc.wait_for_timeout(6000)
        close_nodata()
        sc.locator("#GRID_TOP").click(position={"x": 300, "y": 50}); sc.wait_for_timeout(400)
        rr = sc.evaluate(w.CC_ROWS) or []
        print("확정 포함 | 줄", len(rr), "상태", collections.Counter(r["st"] for r in rr), "유형", collections.Counter(r["mth"] for r in rr))
        print("같은 날·거래처·금액 겹침", sum(c-1 for c in collections.Counter((r["da"], r["nm"], r["total"]) for r in rr).values() if c > 1))
        sc.screenshot(path=r"C:\Users\admin\AppData\Local\Temp\claude\s\567584062600\scratchpad\cc_verify.png")
    finally:
        for x in ctx.pages:
            if "smarta" in x.url: x.close()

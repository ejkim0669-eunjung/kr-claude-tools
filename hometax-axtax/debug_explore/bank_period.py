import sys, re; sys.path.insert(0, r"C:\hometax-axtax")
import wehago_autoslip_send_axtax as w
from playwright.sync_api import sync_playwright
t = w.load_targets({int(sys.argv[1])})[0]
with sync_playwright() as p:
    ctx = p.chromium.connect_over_cdp(w.CDP).contexts[0]
    m = [x for x in ctx.pages if x.url.startswith("https://www.wehago.com/#/main")][0]
    sa = w.open_smarta(ctx, m, t[3], t[2]); w.survey(sa); sc = None
    try:
        el = sa.locator("a.data_svc_card")
        k = [k for k, s in enumerate(el.all_inner_texts()) if w.parse_card(s)[0] == "통장"][0]
        with ctx.expect_page(timeout=20000) as np: el.nth(k).click()
        sc = np.value; sc.wait_for_load_state("domcontentloaded"); sc.wait_for_timeout(6000)
        print("period_wrap", sc.locator("div.period_wrap").count(), "fake", sc.locator("div.period_wrap .fake_inputbox:visible").count())
        print("기간 글씨", [re.sub(r"\s+"," ",x) for x in sc.locator("div.period_wrap").all_inner_texts()])
        print("조회버튼", sc.locator("button:visible", has_text=re.compile(r"^\s*조회\s*$")).count())
        print("필터", [re.sub(r"\s+"," ",b.inner_text()) for b in sc.locator("button.btn_filter:visible").all()])
        w.set_start(sc, sys.argv[2]); print("시작일 바꿈", [re.sub(r"\s+"," ",x) for x in sc.locator("div.period_wrap").all_inner_texts()])
        with sc.expect_response(lambda r: "saac0107/tab1/top/search/select" in r.url, timeout=20000):
            sc.locator("button:visible", has_text=re.compile(r"^\s*조회\s*$")).first.click()
        sc.wait_for_timeout(2000)
        print("조회 뒤 필터", [re.sub(r"\s+"," ",b.inner_text()) for b in sc.locator("button.btn_filter:visible").all()])
    finally:
        if sc and not sc.is_closed(): sc.close()
        sa.close()

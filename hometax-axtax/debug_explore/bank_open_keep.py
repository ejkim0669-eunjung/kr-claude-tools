# 통장 화면만 열어 두기(사람 시연용, 아무것도 안 누름). 사용: python -I debug_explore\bank_open_keep.py 명단번호
import sys; sys.path.insert(0, r"C:\hometax-axtax")
import wehago_autoslip_send_axtax as w
from playwright.sync_api import sync_playwright
t = w.load_targets({int(sys.argv[1])})[0]
with sync_playwright() as p:
    ctx = p.chromium.connect_over_cdp(w.CDP).contexts[0]
    m = [x for x in ctx.pages if x.url.startswith("https://www.wehago.com/#/main")][0]
    sa = w.open_smarta(ctx, m, t[3], t[2]); w.survey(sa)
    el = sa.locator("a.data_svc_card")
    k = [k for k, s in enumerate(el.all_inner_texts()) if w.parse_card(s)[0] == "통장"][0]
    with ctx.expect_page(timeout=20000) as np: el.nth(k).click()
    sc = np.value; sc.wait_for_load_state("domcontentloaded"); sc.wait_for_timeout(4000); sc.bring_to_front()
    print("통장 화면 열어 둠")

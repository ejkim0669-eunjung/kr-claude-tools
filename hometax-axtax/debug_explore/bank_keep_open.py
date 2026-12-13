# 통장 화면을 사람이 보도록 열어 둔다(누르는 것: 시작일·조회·계좌 선택·필터만). 사람이 닫는다.
# 사용: python -I debug_explore\bank_keep_open.py 명단번호 MMDD 계좌번호(1부터) 필터이름
import sys, re; sys.path.insert(0, r"C:\hometax-axtax")
import wehago_autoslip_send_axtax as w
from playwright.sync_api import sync_playwright
row, mmdd, acc, flt = int(sys.argv[1]), sys.argv[2], int(sys.argv[3]), sys.argv[4]
t = w.load_targets({row})[0]
with sync_playwright() as p:
    ctx = p.chromium.connect_over_cdp(w.CDP).contexts[0]
    m = [x for x in ctx.pages if x.url.startswith("https://www.wehago.com/#/main")][0]
    sa = w.open_smarta(ctx, m, t[3], t[2]); w.survey(sa)
    el = sa.locator("a.data_svc_card")
    k = [k for k, s in enumerate(el.all_inner_texts()) if w.parse_card(s)[0] == "통장"][0]
    with ctx.expect_page(timeout=20000) as np: el.nth(k).click()
    sc = np.value; sc.wait_for_load_state("domcontentloaded"); sc.wait_for_timeout(6000)
    if sc.locator(".WSC_LUXDraggableDialog:visible").count():
        print("안내 창이 떠 있음 — 그대로 둠"); sc.bring_to_front(); raise SystemExit
    w.set_start(sc, mmdd)
    sel = sc.locator("select:visible").first
    with sc.expect_response(lambda r: "saac0107/tab1/top/search/select" in r.url, timeout=20000):
        sc.locator("button:visible", has_text=re.compile(r"^\s*조회\s*$")).first.click()
    sc.wait_for_timeout(2000)
    if acc > 1:
        with sc.expect_response(lambda r: "saac0107/tab1/top/search/select" in r.url, timeout=20000):
            sel.select_option(index=acc - 1)
        sc.wait_for_timeout(2000)
    w.bank_filter(sc, flt)
    print(f"명단 {row}번 계좌{acc} '{flt}' 필터, 줄 {len(sc.evaluate(w.BANK_ALL) or [])}")
    sc.bring_to_front()

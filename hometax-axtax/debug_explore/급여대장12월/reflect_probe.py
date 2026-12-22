"""12번: SWSM0301 예수금 내역 12월 조회 → '급여자료로 반영하기' 누른 뒤 뜬 창 문구만 읽고 멈춤(확인 안 누름). 탭은 열어 둠."""
import sys, os, re
sys.path.insert(0, r"C:\hometax-axtax"); sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
import wehago_ins_deduct_check_axtax as w
import wehago_notice_axtax as wn
D = r"C:\hometax-axtax\debug_explore\급여대장12월"
DLG = ".WSC_LUXDialog:visible, .WSC_LUXDraggableDialog:visible"
idx = int(sys.argv[1])
_, name, biz = wn.load_targets({idx})[0]
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(wn.CDP).contexts[0]
    main = [x for x in c.pages if x.url.startswith("https://www.wehago.com/#/main")][0]
    for x in main.locator("button.mainDialog2__close:visible").all(): x.click(); main.wait_for_timeout(800)
    ks = w.candidates(main, biz, name); print("후보", ks)
    sa = w.open_yesu(c, main, biz, ks[0], 2026)
    if isinstance(sa, str): sys.exit(sa)
    q = w.query(sa, 2026, 12)
    print("조회", q is not None, "사원", len(q[1]) if q else None)
    b = sa.locator("button:visible", has_text="급여자료로 반영")
    print("반영 버튼", b.count(), b.all_inner_texts())
    sa.screenshot(path=os.path.join(D, "rf1.png"))
    if b.count() == 1 and "--click" in sys.argv:
        b.click(); sa.wait_for_timeout(2500)
        print("창:", [x.inner_text()[:400] for x in sa.locator(DLG).all()])
        sa.screenshot(path=os.path.join(D, "rf2.png"))

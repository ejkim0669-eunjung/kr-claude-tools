"""24번: 12월 지급일자 창 → 추가입력 → 구분 리스트 열기까지, 단계마다 캡처. 탭은 열어 둠(다음 단계 이어서)."""
import sys, os, re
sys.path.insert(0, r"C:\hometax-axtax"); sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
import wehago_notice_axtax as wn
from wehago_paystmt_sheet_axtax import open_screen, paydays, CDP, DRAG
D = r"C:\hometax-axtax\debug_explore\급여대장12월"
t = wn.load_targets({24})[0]
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(CDP).contexts[0]
    main = [x for x in c.pages if x.url.startswith("https://www.wehago.com/#/main")][0]
    for x in main.locator("button.mainDialog2__close:visible").all(): x.click(); main.wait_for_timeout(800)
    sa, why = open_screen(c, main, t[2], "")
    print("open", why)
    d, rows = paydays(sa, 2026, 12)
    print("12월", rows)
    sa.screenshot(path=os.path.join(D, "c1_list.png"))
    d.get_by_role("button", name="추가입력").click(); sa.wait_for_timeout(2500)
    sa.screenshot(path=os.path.join(D, "c2_after_add.png"))
    print("dialogs:", [x.inner_text()[:60] for x in sa.locator(".WSC_LUXDialog:visible, " + DRAG).all()])
    print("리스트 열기:", sa.locator("div.fakebutton:visible", has_text="리스트 열기").count(),
          "fakeinput:", sa.locator("span.fakeinput:visible").all_inner_texts()[:6])

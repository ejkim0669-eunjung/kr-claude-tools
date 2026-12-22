"""읽기만: 1번 회사 12월 급여자료입력 → 지급일 골라 조회 → '급여대장' 버튼 → 무엇이 뜨는지(새 탭·창) 캡처. 탭은 열어 둠."""
import sys, os, re
sys.path.insert(0, r"C:\hometax-axtax"); sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
import wehago_notice_axtax as wn
from wehago_paystmt_sheet_axtax import open_screen, paydays, CDP
D = r"C:\hometax-axtax\debug_explore\급여대장12월"
DLG = ".WSC_LUXDialog:visible, .WSC_LUXDraggableDialog:visible"
idx = int(sys.argv[1])
t = wn.load_targets({idx})[0]
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(CDP).contexts[0]
    main = [x for x in c.pages if x.url.startswith("https://www.wehago.com/#/main")][0]
    for x in main.locator("button.mainDialog2__close:visible").all(): x.click(); main.wait_for_timeout(800)
    sa, why = open_screen(c, main, t[2], "")
    d, rows = paydays(sa, 2026, 12)
    print("지급일", [(r["dt_pay"], r["num"]) for r in rows])
    d.get_by_role("button", name="확인").click(); sa.wait_for_timeout(1500)
    sa.locator("button:visible", has_text=re.compile("^조회$")).last.click(); sa.wait_for_timeout(4000)
    print("fakeinput", sa.locator("span.fakeinput:visible").all_inner_texts()[:4])
    n0 = len(c.pages)
    sa.locator("button:visible", has_text=re.compile(r"^\s*급여대장\s*$")).first.click(); sa.wait_for_timeout(5000)
    print("새 탭", [x.url[:100] for x in c.pages[n0:]])
    print("창", [x.inner_text()[:200] for x in sa.locator(DLG).all()])
    sa.screenshot(path=os.path.join(D, "pr1.png"))

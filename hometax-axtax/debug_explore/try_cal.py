# 조사용(조회만): 달력 단계별 캡처
import sys, re
sys.path.insert(0, r"C:\hometax-axtax")
from playwright.sync_api import sync_playwright
from wehago_paystmt_close_axtax import open_company
from wehago_payroll_check_axtax import CDP
sys.stdout.reconfigure(encoding="utf-8")
D = r"C:\hometax-axtax\debug_explore\마감조사\cal_%s.png"
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(CDP).contexts[0]
    main = [x for x in c.pages if x.url.startswith("https://www.wehago.com/#/main")][0]
    sa, why = open_company(c, main, "7458601353", "도화기술", "SWET0108")
    ic = sa.locator("span.icon_datefield:visible")
    print("아이콘", ic.count(), [ic.nth(i).bounding_box() for i in range(ic.count())])
    ic.nth(0).click(); sa.wait_for_timeout(1000); sa.screenshot(path=D % 1)
    mb = sa.locator("button:visible", has_text=re.compile(r"^1월$"))
    print("1월 버튼", [mb.nth(i).bounding_box() for i in range(mb.count())])
    ok = sa.locator("button:visible", has_text=re.compile(r"^확인$"))
    print("확인 버튼", [(ok.nth(i).get_attribute("class"), ok.nth(i).bounding_box()) for i in range(ok.count())])
    sa.close()

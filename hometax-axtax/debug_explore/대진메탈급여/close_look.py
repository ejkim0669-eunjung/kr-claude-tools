import sys,os; sys.path.insert(0,r"C:\hometax-axtax"); sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
import wehago_wht_half_axtax as H
with sync_playwright() as p:
    c=p.chromium.connect_over_cdp(H.CDP).contexts[0]
    with H.open_smarta(c,H.wehago_main(c),"대진메탈",quick="급여") as sa:
        for b in sa.locator("button[class*=commonDialog][class*=__close]:visible").all(): b.click()
        sa.locator("a#menu_3").click(); sa.wait_for_timeout(1200); sa.locator("a#SWTA0101.text_link").click(); sa.wait_for_timeout(4500)
        j,_=H.query(sa,7,12,"확인"); print("yn_close",j["header"]["yn_close"])
        if j["header"]["yn_close"]=="2": sys.exit()
        sa.get_by_role("button",name="마감",exact=True).click(); sa.wait_for_timeout(2500)
        sa.screenshot(path=os.path.join(os.path.dirname(os.path.abspath(__file__)),"마감창.png"))
        for d in sa.locator("._isDialog:visible").all():
            b=d.bounding_box(); print("창",b,d.get_attribute("class"),d.inner_text()[-200:].replace("\n"," / "),[x.inner_text() for x in d.locator("button:visible").all()])

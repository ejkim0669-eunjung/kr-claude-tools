import sys, os, re
sys.path.insert(0, r"C:\hometax-axtax")
import openpyxl
from playwright.sync_api import sync_playwright
from axtax_common import CDP, wehago_main, open_smarta
from wehago_yearend_check_axtax import LIST
sys.stdout.reconfigure(encoding="utf-8")
k = int(sys.argv[1])
rows = list(openpyxl.load_workbook(LIST, data_only=True, read_only=True).active.iter_rows(min_row=2, values_only=True))
biz = re.sub(r"\D", "", str(rows[k - 1][3] or ""))
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(CDP).contexts[0]
    main = wehago_main(c)
    with open_smarta(c, main, biz, quick="급여") as sa:
        for b in sa.locator("button[class*=commonDialog][class*=__close]:visible").all(): b.click()
        yb = sa.locator("button.ls_roundselect_btn:visible")
        print("버튼", yb.count(), yb.all_inner_texts(), sa.url[-60:])
        yb.first.click(); sa.wait_for_timeout(1500)
        sa.screenshot(path="yr.png")
        print(sa.evaluate("""()=>[...document.querySelectorAll('li')].filter(e=>e.offsetParent&&/^\\s*20\\d\\d\\s*$/.test(e.innerText)).map(e=>e.innerText.trim()+'|'+e.className)"""))
        yb.first.click(); sa.wait_for_timeout(800)

"""읽기만: 한 회사 11·12월 지급일 목록(pay_right) 칸 보기."""
import sys, os, json
sys.path.insert(0, r"C:\hometax-axtax"); sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
import wehago_notice_axtax as wn
from wehago_paystmt_sheet_axtax import open_screen, paydays, CDP
idx = int(sys.argv[1])
t = [x for x in wn.load_targets(set()) if x[0] == idx][0]
OUT = r"C:\hometax-axtax\debug_explore\급여대장12월"
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(CDP).contexts[0]
    main = [x for x in c.pages if x.url.startswith("https://www.wehago.com/#/main")][0]
    for x in main.locator("button.mainDialog2__close:visible").all(): x.click(); main.wait_for_timeout(800)
    sa, why = open_screen(c, main, t[2], "")
    print("open", why)
    if sa:
        for m in (12, 11):
            d, rows = paydays(sa, 2026, m)
            print(m, "rows:", json.dumps([{k: v for k, v in r.items() if k in ("dt_pay","fg_pay","nm_fg_pay","num","fg_name","ym_rvrs")} for r in rows] if d else rows, ensure_ascii=False))
            if d:
                print(" keys:", list(rows[0].keys()) if rows else None)
                sa.screenshot(path=os.path.join(OUT, f"p1_{idx}_{m}.png"))
                d.locator("span.WSC_LUXSpriteIcon:visible").first.click(); sa.wait_for_timeout(1000)
        input("엔터로 닫기") if len(sys.argv) > 2 else None
        sa.close()

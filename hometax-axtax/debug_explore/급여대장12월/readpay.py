"""읽기만: 회사 귀속월 지급일 골라 조회 → swsa0101/pay 응답의 사원 수·data_3/4 합 (금액은 자릿수만 출력, 전체는 json)."""
import sys, os, re, json
sys.path.insert(0, r"C:\hometax-axtax"); sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
import wehago_notice_axtax as wn
from wehago_paystmt_sheet_axtax import open_screen, paydays, CDP
idx, m = int(sys.argv[1]), int(sys.argv[2])
t = wn.load_targets({idx})[0]
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(CDP).contexts[0]
    main = [x for x in c.pages if x.url.startswith("https://www.wehago.com/#/main")][0]
    for x in main.locator("button.mainDialog2__close:visible").all(): x.click(); main.wait_for_timeout(800)
    sa, why = open_screen(c, main, t[2], "")
    d, rows = paydays(sa, 2026, m)
    print(m, "지급일:", [(r["dt_pay"], r["fg_pay"], r["num"]) for r in rows])
    res = []
    sa.on("response", lambda r: res.append(r) if "swsa0101" in r.url else None)
    d.get_by_role("button", name="확인").click() if d.get_by_role("button", name="확인").count() else None
    sa.wait_for_timeout(1000)
    sa.locator("button:visible", has_text=re.compile("^조회$")).last.click(); sa.wait_for_timeout(5000)
    print("응답:", sorted({re.sub(r"\?.*", "", r.url.split("/api/")[-1]) for r in res}))
    sa.screenshot(path=rf"C:\hometax-axtax\debug_explore\급여대장12월\read_{idx}_{m}.png")
    sa.close()

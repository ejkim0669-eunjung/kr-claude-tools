# 통장이체중복_오늘.txt 의 줄 상태 다시 읽기(조회·계좌 선택만)
import sys, re, datetime; sys.path.insert(0, r"C:\hometax-axtax")
import wehago_autoslip_send_axtax as w
from playwright.sync_api import sync_playwright
f = r"C:\hometax-axtax\통장이체중복_%s.txt" % datetime.date.today().strftime("%Y%m%d")
want = [l.split("\t") for l in open(f, encoding="utf-8").read().splitlines()]
with sync_playwright() as p:
    ctx = p.chromium.connect_over_cdp(w.CDP).contexts[0]
    sc = [x for x in ctx.pages if x.locator("button#TRANSDATA").count()][-1]
    sel = sc.locator("select:visible").first
    cur = sel.evaluate("s=>s.selectedIndex")
    with sc.expect_response(lambda r: "saac0107/tab1/top/search/select" in r.url, timeout=20000):
        sc.locator("button:visible", has_text=re.compile(r"^\s*조회\s*$")).first.click()
    sc.wait_for_timeout(2000)
    st = {}
    for k in range(sel.locator("option").count()):
        if k:
            with sc.expect_response(lambda r: "saac0107/tab1/top/search/select" in r.url, timeout=20000):
                sel.select_option(index=k)
            sc.wait_for_timeout(2000)
        w.bank_filter(sc, "전체")
        for r in sc.evaluate(w.BANK_ALL) or []: st[(k, r["key"])] = r["st"]
    for l in want:
        a = int(l[0][2:]) - 1; key = l[2][2:]
        print(l[0], l[1][4:], "전 상태", l[3][2:], "→ 지금", st.get((a, key), "줄 없음"))
    sel.select_option(index=cur)

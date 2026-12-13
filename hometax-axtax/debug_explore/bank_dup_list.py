# 열려 있는 통장 화면에서 이체중복 출금 줄 찾기(조회·계좌 선택만, 아무것도 안 고침). 상세(금액·적요)는 파일로만.
import sys, re, datetime; sys.path.insert(0, r"C:\hometax-axtax")
import wehago_autoslip_send_axtax as w
from playwright.sync_api import sync_playwright
ROWS = w.BANK_ALL.replace("wd:Number(v.withdraw_amount)||0", "wd:Number(v.withdraw_amount)||0, good:String(v.nm_good||''), sang:String(v.nm_sang_acctit||'')")
with sync_playwright() as p:
    ctx = p.chromium.connect_over_cdp(w.CDP).contexts[0]
    sc = [x for x in ctx.pages if "saac0107" in x.url.lower() or x.locator("button#TRANSDATA").count()][-1]
    w.set_start(sc, "1001")
    sel = sc.locator("select:visible").first
    with sc.expect_response(lambda r: "saac0107/tab1/top/search/select" in r.url, timeout=20000):
        sc.locator("button:visible", has_text=re.compile(r"^\s*조회\s*$")).first.click()
    sc.wait_for_timeout(2000)
    acc = []
    for k in range(sel.locator("option").count()):
        if k:
            with sc.expect_response(lambda r: "saac0107/tab1/top/search/select" in r.url, timeout=20000):
                sel.select_option(index=k)
            sc.wait_for_timeout(2000)
        w.bank_filter(sc, "전체"); acc.append(sc.evaluate(ROWS) or [])
    dups = w.transfer_dups(acc)
    out = r"C:\hometax-axtax\통장이체중복_%s.txt" % datetime.date.today().strftime("%Y%m%d")
    with open(out, "w", encoding="utf-8") as f:
        for a, keys in dups.items():
            for r in acc[a]:
                if r["key"] in keys:
                    f.write(f"계좌{a+1}\t{r['d']}\t전표{r['key']}\t상태{r['st']}\t출금{r['wd']:,}\t적요 {r['good']}\t상대 {r['sang']}\n")
                    print(f"계좌{a+1} {r['d'][4:6]}-{r['d'][6:]} 상태 {r['st']} 상대계정 {r['sang'] or '-'} 금액 {len(str(r['wd']))}자리")
    print("합계", sum(map(len, dups.values())), "줄 →", out)
    sel.select_option(index=0)

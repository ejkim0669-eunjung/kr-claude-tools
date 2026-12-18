# 일반전표 한 날짜 조회 → 대상 차변 줄 계정·거래처 편집칸 값 읽고 취소(쓰지 않음)
import sys, re
sys.path.insert(0, r"C:\hometax-axtax")
sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
import wehago_research_salary_axtax as W
W.FIRM = "아이러브안과의원"
md, amt = sys.argv[1], int(sys.argv[2])
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(W.CDP).contexts[0]
    t = [x for x in c.pages if "SABK0102" in x.url]
    W.firm_tab = lambda c, k: (t[0], False)
    sa = W.open_slip(c)
    rows = W.show_period(sa, md, md)
    idx = [i for i, r in enumerate(rows) if str(r.get("ty_gubn")) == "3" and int(r.get("mn_bungae1") or 0) == amt]
    print("후보", idx, [(rows[i]["no_acct"], rows[i]["cd_acctit"], rows[i].get("cd_trade"), rows[i].get("nm_trade")) for i in idx])
    for col in ("cd_acctit", "cd_trade"):
        i = idx[0]
        sa.evaluate(f"() => {{ const g = Grids.getActiveGrid(); g.setCurrent({{dataRow: {i}, column: '{col}'}}); g.showEditor(); }}"); sa.wait_for_timeout(600)
        print(col, repr(sa.evaluate("() => { const e = document.activeElement; return e.tagName === 'INPUT' ? e.value : e.tagName; }")))
        sa.evaluate("() => Grids.getActiveGrid().cancel()"); sa.wait_for_timeout(400)

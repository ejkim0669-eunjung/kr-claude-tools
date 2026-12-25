"""본점 계정별원장 108·112·120 (읽기만) → 매출전표 실제 차변계정."""
import sys, json, os, collections, re, time
sys.path.insert(0, r"C:\hometax-axtax"); sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
import wehago_yeoksam_ar_axtax as Y, wehago_research_salary_axtax as W
HERE = os.path.dirname(os.path.abspath(__file__)); t0 = time.time()
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(W.CDP).contexts[0]; c.set_default_timeout(10000)
    T = [x for x in c.pages if "smarta.wehago.com/#/smarta/account" in x.url and "SAAC" not in x.url and Y.tab_title_ok(x.title())]
    assert len(T) == 1; sa = T[0]; sa.bring_to_front()
    if "SABK0107" not in sa.url:
        sa.evaluate("() => { const h = location.hash, q = h.indexOf('?'); location.hash = '#/smarta/account/SABK0107' + (q >= 0 ? h.slice(q) : ''); }"); sa.wait_for_timeout(6000)
    sa.locator("button:visible", has_text="조회").last.click(); sa.wait_for_timeout(5000)
    out = {}
    try:
        for code in ("108", "112", "120"):
            got = []; h = lambda r: got.append(r) if "jungi_slip" in r.url else None; sa.on("response", h)
            cell = sa.locator("div,td,span", has_text=re.compile(rf"^\s*{code}\s*$")).locator("visible=true")
            print(code, "칸", cell.count())
            if cell.count(): cell.first.click(); sa.wait_for_timeout(5000)
            sa.remove_listener("response", h)
            if not got: print("응답 없음"); continue
            R = got[-1].json(); out[code] = R
            print(code, len(R), {str(r.get("cd_acctit")) for r in R}, collections.Counter(str(r.get("da_date_all"))[:6] for r in R))
            print([k for k in R[len(R)//2]])
    finally:
        sa.screenshot(path=os.path.join(HERE, "ledger.png"))
    json.dump(out, open(os.path.join(HERE, "ledger.json"), "w", encoding="utf-8"), ensure_ascii=False, default=str)
print(f"{time.time()-t0:.0f}초")

"""본점 매입매출전표 7~12월 json (읽기만)."""
import sys, json, os, collections, time
sys.path.insert(0, r"C:\hometax-axtax"); sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
import wehago_yeoksam_ar_axtax as Y, wehago_research_salary_axtax as W, ilove_slip_axtax as L
L.YEAR = 2026; t0 = time.time()
HERE = os.path.dirname(os.path.abspath(__file__))
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(W.CDP).contexts[0]; c.set_default_timeout(10000)
    T = [x for x in c.pages if "smarta.wehago.com/#/smarta/account" in x.url and "SAAC" not in x.url and Y.tab_title_ok(x.title())]
    print("본점 탭", len(T)); assert len(T) == 1
    sa = T[0]; sa.bring_to_front()
    if "SABK0103" not in sa.url:
        sa.evaluate("() => { const h = location.hash, q = h.indexOf('?'); location.hash = '#/smarta/account/SABK0103' + (q >= 0 ? h.slice(q) : ''); }"); sa.wait_for_timeout(7000)
        L.cancel_cfg(sa); sa.get_by_text("기간", exact=True).first.click(); sa.wait_for_timeout(1200)
    out = {m: L.query(sa, m)[0] for m in range(7, 13)}
    for m, R in out.items(): print(m, len(R), collections.Counter(str(r.get("cd_dept")) for r in R if str(r["ty_mth2"]) == "11"))
    json.dump(out, open(os.path.join(HERE, "sabk0103.json"), "w", encoding="utf-8"), ensure_ascii=False)
print(f"{time.time()-t0:.0f}초")

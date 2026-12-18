# 매입매출전표 3월 조회 → 50001(3/9 한국지하수) 줄 골라 아래 분개 화면 캡처(읽기만) — 2026-12-10
import sys, os, json
sys.path.insert(0, r"C:\hometax-axtax")
from playwright.sync_api import sync_playwright
import wehago_research_salary_axtax as W, ilove_slip_axtax as L
sys.stdout.reconfigure(encoding="utf-8")
W.FIRM = "케이엔태경이엔씨"; L.YEAR = 2026
HERE = r"C:\hometax-axtax\debug_explore\케이엔태경이엔씨_지방세"
got = []
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(W.CDP).contexts[0]
    sa, _ = W.firm_tab(c, "account"); sa.bring_to_front()
    sa.evaluate("() => { const h = location.hash, q = h.indexOf('?'); location.hash = '#/smarta/account/SABK0103' + (q >= 0 ? h.slice(q) : ''); }"); sa.wait_for_timeout(7000)
    L.cancel_cfg(sa); sa.get_by_text("기간", exact=True).first.click(); sa.wait_for_timeout(1500)
    sa.on("response", lambda r: got.append(r) if "sabk0103" in r.url and r.request.method == "GET" else None)
    rows, _ = L.query(sa, 3)
    i = [k for k, r in enumerate(rows) if str(r.get("da_date")) == "20260309" and int(r.get("no_acct")) == 50001]
    print("3월 줄", len(rows), "50003 위치", i)
    got.clear()
    sa.evaluate(f"() => {{ const g = Grids.getActiveGrid(); g.setFocus(); g.setCurrent({{dataRow: {i[0]}, column: 'nm_trade'}}); }}"); sa.wait_for_timeout(3000)
    sa.screenshot(path=os.path.join(HERE, "매입매출_0309.png"))
    for r in got:
        try:
            b = r.json(); print(r.url.split("?")[0][-50:], json.dumps(b, ensure_ascii=False)[:100].count("cd_acctit"))
            if "cd_acctit" in json.dumps(b): json.dump(b, open(os.path.join(HERE, "매입매출_0309_분개.json"), "w", encoding="utf-8"), ensure_ascii=False)
        except Exception: pass

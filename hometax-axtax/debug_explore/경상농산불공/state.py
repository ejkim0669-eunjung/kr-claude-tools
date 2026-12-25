# 읽기만: 10·11월 가락 관리비 매입매출전표 위 줄·분개 → state_<이름>.json 저장, 화면엔 금액 가림 (2026-12-24)
import sys, os, json
sys.path.insert(0, r"C:\hometax-axtax")
from playwright.sync_api import sync_playwright
import wehago_research_salary_axtax as W, ilove_slip_axtax as L
sys.stdout.reconfigure(encoding="utf-8")
W.FIRM = "경상농산"; L.YEAR = 2026
HERE = os.path.dirname(os.path.abspath(__file__))
m = lambda k, v: f"{len(str(abs(int(float(v)))))}자리" if k.startswith("mn") and v not in (None, "", 0, "0") else v
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(W.CDP).contexts[0]
    tabs = [x for x in c.pages if "SABK0103" in x.url and "경상농산" in x.locator("body").inner_text()[:3000]]
    if tabs: sa = tabs[0]; sa.bring_to_front()
    else:
        sa = W.open_slip(c); sa.bring_to_front()
        sa.evaluate("() => { location.hash = location.hash.replace(/SABK\\d{4}/, 'SABK0103'); }"); sa.wait_for_timeout(7000)
        L.cancel_cfg(sa); sa.get_by_text("기간", exact=True).first.click(); sa.wait_for_timeout(1500)
    if "SABK0103" not in sa.url: raise SystemExit("매입매출전표 아님 — 멈춤")
    out = {}
    for mon in (10, 11):
        rows, _ = L.query(sa, mon)
        print(mon, "월", len(rows), "줄")
        hit = [r for r in rows if str(r["da_date"]) == f"2026{mon}15" and "가락" in str(r.get("nm_trade"))]
        for s in hit:
            sq = str(s["sq_acttax1"]); i = L.row_index(sa, sq)
            for _ in range(2):
                try:
                    with sa.expect_response(lambda x: f"/smarta/sabk0103/{sq}/" in x.url, timeout=8000) as rr:
                        sa.evaluate(f"() => Grids.getActiveGrid().setCurrent({{dataRow: {i}, column: 'nm_trade'}})")
                    break
                except Exception:
                    sa.evaluate(f"() => Grids.getActiveGrid().setCurrent({{dataRow: {0 if i else 1}, column: 'nm_trade'}})"); sa.wait_for_timeout(1500)
            else: raise SystemExit("분개 못 읽음 — 멈춤")
            b = json.loads(rr.value.body()); ls = b["resultData"] if isinstance(b, dict) else b
            out[f"{mon}-{s['no_acct']}"] = {"row": s, "lines": ls}
            print("==", mon, s["no_acct"], {k: m(k, v) for k, v in s.items() if v not in (None, "", 0, "0")})
            for l in ls: print("   ", {k: m(k, v) for k, v in l.items() if v not in (None, "", 0, "0") and k[:2] in ("cd", "nm", "mn", "ty")})
    json.dump(out, open(os.path.join(HERE, f"state_{sys.argv[1]}.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    sa.screenshot(path=os.path.join(HERE, f"state_{sys.argv[1]}.png"))

# 읽기만: 11월 57.카과 매입매출전표 분개 + 1/1~12/24 일반전표 → 카과_회사.json (2026-12-24)
import sys, os, json
sys.path.insert(0, r"C:\hometax-axtax")
from playwright.sync_api import sync_playwright
import wehago_research_salary_axtax as W, ilove_slip_axtax as L
sys.stdout.reconfigure(encoding="utf-8")
FIRM = sys.argv[1]; W.FIRM = FIRM; L.YEAR = 2026
HERE = os.path.dirname(os.path.abspath(__file__))
def lines(sa, sq):
    i = L.row_index(sa, sq)
    for _ in range(2):
        try:
            with sa.expect_response(lambda x: f"/smarta/sabk0103/{sq}/" in x.url and x.request.method == "GET", timeout=6000) as rr:
                sa.evaluate(f"() => Grids.getActiveGrid().setCurrent({{dataRow: {i}, column: 'nm_trade'}})")
            b = json.loads(rr.value.body()); return b["resultData"] if isinstance(b, dict) else b
        except Exception:
            sa.evaluate(f"() => Grids.getActiveGrid().setCurrent({{dataRow: {0 if i else 1}, column: 'nm_trade'}})"); sa.wait_for_timeout(1200)
    raise SystemExit("분개를 못 읽음 — 멈춤")
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(W.CDP).contexts[0]
    sa = W.open_slip(c); sa.bring_to_front()
    gen = W.show_period(sa, "0101", "1224")
    print(FIRM, "일반전표", len(gen), "줄", flush=True)
    sa.evaluate("() => { location.hash = location.hash.replace(/SABK\\d{4}/, 'SABK0103'); }"); sa.wait_for_timeout(7000)
    L.cancel_cfg(sa); sa.get_by_text("기간", exact=True).first.click(); sa.wait_for_timeout(1500)
    rows, _ = L.query(sa, 11)
    out = [{"row": r, "lines": lines(sa, str(r["sq_acttax1"]))} for r in rows if str(r["ty_mth2"]) == "57"]
    json.dump({"gen": gen, "kagwa": out}, open(os.path.join(HERE, f"카과_{FIRM}.json"), "w", encoding="utf-8"), ensure_ascii=False)
    print("카과", len(out)); sa.close()

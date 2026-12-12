# 매입매출전표입력(SABK0103) 목록·분개 필드 조사(읽기만, 값은 안 찍음) — 2026-12-08 채권채무코드 참고용
import sys, os, re, json, collections
sys.path.insert(0, r"C:\hometax-axtax")
from playwright.sync_api import sync_playwright
import wehago_research_salary_axtax as W, ilove_slip_axtax as L
sys.stdout.reconfigure(encoding="utf-8")
W.FIRM = "한국대학봉사회"
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(W.CDP).contexts[0]
    sa = W.open_slip(c); sa.bring_to_front()
    sa.evaluate("() => { location.hash = location.hash.replace('SABK0102', 'SABK0103'); }"); sa.wait_for_timeout(7000)
    L.cancel_cfg(sa)
    sa.locator(':visible', has_text=re.compile(r'^기간$')).last.click(); sa.wait_for_timeout(1500)
    print("url ok", "SABK0103" in sa.url)
    rows, last = L.query(sa, 7)
    print("7월 줄", len(rows)); print("keys", sorted(rows[0].keys()))
    print("ty_bungae", collections.Counter(str(r.get("ty_bungae")) for r in rows), "ty_mth", collections.Counter(str(r.get("ty_mth")) for r in rows))
    for bun in ("2", "3"):
        r = next((r for r in rows if str(r.get("ty_bungae")) == bun), None)
        if not r: continue
        sq = r["sq_acttax1"]; i = L.row_index(sa, sq)
        with sa.expect_response(lambda x: f"/smarta/sabk0103/{sq}/" in x.url, timeout=15000) as rr:
            sa.evaluate(f"()=>Grids.getActiveGrid().setCurrent({{dataRow:{i},column:'nm_trade'}})")
        b = json.loads(rr.value.body()); ls = b["resultData"] if isinstance(b, dict) else b
        print("분개", bun, "keys", sorted(ls[0].keys()))
        print("  줄", [(l.get("cd_acctit"), l.get("ty_gubn"), bool((l.get("cd_trade") or "").strip()), l.get("cd_trade") == r.get("cd_trade")) for l in ls])
        sa.wait_for_timeout(1500)

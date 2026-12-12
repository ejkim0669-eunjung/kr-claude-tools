# 에이블투앤티포 매입매출전표 몇 줄의 분개(계정·거래처·금액) → json. 읽기만(줄 선택만). ilove_slip verify 복사.
# 사용: python -I sabk0103_bungae.py  (TARGET 안 (월, 날짜, 상호 글자))
import sys, os, json
sys.path.insert(0, r"C:\hometax-axtax")
sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
import wehago_research_salary_axtax as W
import ilove_slip_axtax as L
W.FIRM = "에이블투앤티포"; L.YEAR = 2026
TARGET = [(7, "20260707", "거제주조"), (9, "20260922", "수성"), (10, "20261017", "모도리"), (11, "20261114", "모도리"),
          (11, "20261110", "라온"), (11, "20261117", "피터팬")]
out = {}
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(W.CDP).contexts[0]
    sa = W.open_slip(c)
    sa.evaluate("() => { location.hash = location.hash.replace(/SABK\\d{4}/, 'SABK0103'); }"); sa.wait_for_timeout(7000)
    L.cancel_cfg(sa)
    sa.get_by_text("기간", exact=True).first.click(); sa.wait_for_timeout(1500)
    for m in sorted({t[0] for t in TARGET}):
        rows, _ = L.query(sa, m); sa.wait_for_timeout(1500)
        for mm, d, key in TARGET:
            if mm != m:
                continue
            for h in [r for r in rows if str(r["da_date"]) == d and key in str(r.get("nm_trade"))]:
                sq = h["sq_acttax1"]
                i = L.row_index(sa, sq)
                with sa.expect_response(lambda r: f"/smarta/sabk0103/{sq}/" in r.url, timeout=15000) as rr:
                    L.ev(sa, f"()=>{L.G}.setCurrent({{dataRow:{i},column:'nm_trade'}})")
                b = json.loads(rr.value.body()); lines = b["resultData"] if isinstance(b, dict) else b
                out[f"{d}_{h['no_acct']}_{key}"] = [dict(acct=l.get("cd_acctit"), nm=l.get("nm_acctit"), trade=l.get("nm_trade"),
                                                        dr=l.get("mn_bungae1"), cr=l.get("mn_bungae2")) for l in lines]
                print(d, h["no_acct"], key, [(l.get("nm_acctit"), "차" if float(l.get("mn_bungae1") or 0) else "대") for l in lines])
                sa.wait_for_timeout(800)
    json.dump(out, open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "매입매출_분개_6줄.json"), "w", encoding="utf-8"), ensure_ascii=False, default=str)
    W.open_slip(c)

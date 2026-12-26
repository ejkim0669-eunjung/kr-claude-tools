# -*- coding: utf-8 -*-
"""한미식품 [원천] 월별급상여수당지급현황(SWSA0105, 귀속기준 1~12월) 전체 탭 → 월별 지급·공제·인원 합만 won.json (조회만, 사람별 자료 안 남김, 2026-12-25)."""
import sys, os, re, json, time
HERE = os.path.dirname(os.path.abspath(__file__)); sys.path.insert(0, os.path.dirname(os.path.dirname(HERE))); sys.stdout.reconfigure(encoding="utf-8")
import wehago_paystmt_sheet_axtax as S, wehago_paystmt_year_check_axtax as Q
from playwright.sync_api import sync_playwright
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(S.CDP).contexts[0]
    m = [x for x in c.pages if x.url.startswith("https://www.wehago.com/#/main")][0]
    hr = lambda: {id(x) for x in c.pages if "/humanresource/" in x.url}
    t0 = time.time(); base = hr()      # 다른 세션이 막 회사 탭을 연 직후에만 검색칸을 쓴다(서로 안 부딪히게)
    while hr() <= base and time.time() - t0 < 40: m.wait_for_timeout(300)
    sa, why = S.open_screen(c, m, "한미식품", "한미식품", menu="SWSA0105")
    if not sa: raise SystemExit(why)
    try:
        L = []
        sa.on("response", lambda r: L.append(r) if "/swsa0105/" in r.url and "/total/" in r.url else None)
        Q.click_query(sa)
        if not Q.wait_for(sa, lambda: L, 30): raise SystemExit("응답 없음")
        assert "dm_fndbegin=202601" in L[0].url and "dm_fndend=202612" in L[0].url and "search_type=0" in L[0].url, "조회 조건"
        tot = [x for x in L[0].json() if str(x.get("cd_emp") or "").strip()]
        out = {k: [round(sum(Q.f0(x[f"mon_{k:02d}_ji"]) for x in tot)), round(sum(Q.f0(x[f"mon_{k:02d}_gong"]) for x in tot)), sum(bool(Q.f0(x[f"mon_{k:02d}_ji"])) for x in tot)] for k in range(1, 13)}
        json.dump(out, open(os.path.join(HERE, "won.json"), "w", encoding="utf-8")); print("원천", len(tot), "명", {k: v[2] for k, v in out.items()})
    finally: sa.close()

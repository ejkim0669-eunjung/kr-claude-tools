# -*- coding: utf-8 -*-
"""위하고 매입매출장(SABK0116) 경상농산 조회 → 응답 줄 저장 + 매입 유형별 월 공급가액 (조회만).
부품: wehago_card_cash_match_axtax 의 query_wehago(회사 열기→매입매출장→조회, 탭 닫음)·verify_wehago(월계 대조)·month_of."""
import sys, os, json, collections
sys.path.insert(0, r"C:\hometax-axtax")
sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
import wehago_card_cash_match_axtax as w
HERE = os.path.dirname(os.path.abspath(__file__))
biz = open(os.path.join(HERE, "bizno.txt")).read().strip()
with sync_playwright() as p:
    ctx = p.chromium.connect_over_cdp(w.CDP).contexts[0]
    mains = [pg for pg in ctx.pages if pg.url.startswith("https://www.wehago.com/#/main")]
    if len(mains) != 1: sys.exit(f"위하고 메인 탭 {len(mains)}개")
    rows, post = w.query_wehago(ctx, mains[0], biz)
w.verify_wehago(rows)
json.dump({"post": post, "rows": rows}, open(os.path.join(HERE, "inv", "위하고_매입매출장.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
agg = collections.defaultdict(lambda: [0, 0])   # (유형, 월) → [건수, 공급가액]
for r in rows:
    if r.get("ty_col") is None and r.get("ty_mth") == 2:
        k = (r.get("ty_mth2"), w.month_of(r.get("dm_gubun")))
        agg[k][0] += 1; agg[k][1] += round(r.get("mn_mnam") or 0)
print("조회 기간:", {k: v for k, v in post.items() if k.startswith(("dt", "da"))})
for (t, m), (n, a) in sorted(agg.items(), key=lambda x: (x[0][0] or 0, str(x[0][1]))):
    print(f"매입 유형 {t} {m}: {n}건, {len(str(abs(a)))}자리")

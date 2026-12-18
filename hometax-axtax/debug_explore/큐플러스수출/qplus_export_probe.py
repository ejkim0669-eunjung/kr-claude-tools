"""큐플러스 매입매출전표(SABK0103) 2026년 수출(16)·외국 거래처 줄과 분개를 읽기만 → json. 화면엔 건수만.
인자: 시작월 끝월 [연도]"""
import json, os, sys
sys.path.insert(0, r"C:\hometax-axtax")
import ilove_slip_axtax as L
from axtax_common import wehago_main, open_smarta
from playwright.sync_api import sync_playwright

a = sys.argv[1:]
months = range(int(a[0]), int(a[1]) + 1) if len(a) > 1 else range(1, 13)
if len(a) > 2:
    L.YEAR = int(a[2])
OUT = os.path.join(os.path.dirname(os.path.abspath(__file__)), f"qplus_export_rows_{L.YEAR}.json")


def to_menu(sa):
    promo = sa.locator("button[class*=commonDialog][class*=__close]:visible")
    if promo.count():
        promo.first.click(); sa.wait_for_timeout(800)
    link = sa.locator(f"a#{L.MENU}")
    for i in range(1, 10):
        if link.filter(visible=True).count():
            break
        mb = sa.locator(f"a#menu_{i}")
        if mb.count():
            mb.first.click(); sa.wait_for_timeout(1200)
    if not link.filter(visible=True).count():
        raise SystemExit("매입매출전표입력 메뉴를 못 찾음 — 멈춤")
    link.filter(visible=True).first.click(); sa.wait_for_timeout(5000)
    L.cancel_cfg(sa)
    if L.MENU not in sa.url:
        raise SystemExit("매입매출전표입력 화면으로 못 옮김 — 멈춤")


with sync_playwright() as p:
    ctx = p.chromium.connect_over_cdp(L.CDP).contexts[0]
    main = wehago_main(ctx)
    found, keys = [], None
    with open_smarta(ctx, main, "5398802479") as sa:
        print("회사 탭:", sa.title())
        to_menu(sa)
        for m in months:
            rows, _ = L.query(sa, m)
            if rows and keys is None:
                keys = list(rows[0].keys())
            hit = [r for r in rows if str(r.get("ty_mth2")) in ("16", "12", "19")
                   or any(w in str(r.get("nm_trade") or "").upper() for w in ("ASIA", "아시아"))]
            for r in hit:
                sq = r["sq_acttax1"]; i = L.row_index(sa, sq)
                with sa.expect_response(lambda x: f"/smarta/sabk0103/{sq}/" in x.url, timeout=15000) as rr:
                    L.ev(sa, f"()=>{L.G}.setCurrent({{dataRow:{i},column:'nm_trade'}})")
                b = json.loads(rr.value.body())
                r["_bungae"] = b["resultData"] if isinstance(b, dict) else b
                sa.wait_for_timeout(600)
            found += hit
            print(f"{L.YEAR}-{m:02d}: 전체 {len(rows)}줄, 수출·외국 {len(hit)}줄")
            sa.wait_for_timeout(2000)
    json.dump({"keys": keys, "rows": found}, open(OUT, "w", encoding="utf-8"), ensure_ascii=False, indent=1, default=str)
    print("저장:", OUT, "줄", len(found))


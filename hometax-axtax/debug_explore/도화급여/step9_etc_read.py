# -*- coding: utf-8 -*-
"""조사: 열려 있는 SWET0102(도화구조)에서 지급년월 월별 조회만. 응답 json·사진 저장, 줄 수·코드·소득구분·날짜만 출력(이름·금액 안 씀)."""
import sys, os, re, json
sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
OUT = os.path.dirname(os.path.abspath(__file__))


def close_notice(sa):
    for _ in range(3):
        d = sa.locator(".WSC_LUXDialog:visible, .WSC_LUXDraggableDialog:visible").filter(has_text="공제율(필요경비) 변경 안내")
        if not d.count():
            return
        d.first.locator("button", has_text="확").first.click(); sa.wait_for_timeout(800)
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp("http://127.0.0.1:9333").contexts[0]
    sa = [pg for pg in c.pages if "SWET0102" in pg.url][-1]
    for m in map(int, sys.argv[1:]):
        close_notice(sa)
        sa.locator("div.fakebutton:visible", has_text="달력 열기").first.click(); sa.wait_for_timeout(1000)
        b = sa.locator("td.date_day button:visible", has_text=re.compile(rf"^{m}월$"))
        if b.count() != 1:
            sys.exit(f"{m}월 버튼 {b.count()}개")
        b.click(); sa.wait_for_timeout(1000)
        ok = sa.get_by_role("button", name="확인", exact=True)
        if ok.count() and ok.last.is_visible():
            ok.last.click(); sa.wait_for_timeout(800)
        sa.wait_for_timeout(1500); close_notice(sa)
        got = sa.locator("span.fakeinput:visible").first.inner_text().strip()
        if got != f"2026.{m:02d}":
            sys.exit(f"지급년월이 {got}")
        resp = []
        h = lambda r: resp.append(r) if "/smarta/" in r.url and "swet0102" in r.url.lower() else None
        sa.on("response", h)
        sa.get_by_role("button", name="조회", exact=True).click(); sa.wait_for_timeout(4000)
        close_notice(sa)
        sa.remove_listener("response", h)
        sa.screenshot(path=os.path.join(OUT, f"SWET0102_{m:02d}월.png"))
        alerts = [t[:120].replace(chr(10), " / ") for t in sa.locator(".WSC_LUXDialog:visible").all_inner_texts()]
        print(f"== {m}월  창:{alerts}  응답:{[r.url.split('?')[0][-45:] for r in resp]}")
        for r in resp:
            try:
                j = r.json()
            except Exception:
                continue
            json.dump(j, open(os.path.join(OUT, f"SWET0102_{m:02d}_{r.url.split('?')[0].rstrip('/').split('/')[-1]}.json"), "w", encoding="utf-8"), ensure_ascii=False)
            for k, v in (j.items() if isinstance(j, dict) else []):
                if isinstance(v, list) and v and isinstance(v[0], dict):
                    print("  ", k, len(v), "키:", list(v[0].keys())[:20])
        if alerts:
            sa.locator(".WSC_LUXDialog:visible").get_by_role("button", name="확인").first.click(); sa.wait_for_timeout(600)

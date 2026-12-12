# -*- coding: utf-8 -*-
"""조사(읽기만): 열린 SWYM0101 에서 '중도' 탭 → 조회. 응답 json·사진 저장, 사원 줄 수·코드·완료 표시만 출력. 사원 줄은 누르지 않음(누르면 정산 자료가 만들어질 수 있음)."""
import sys, os, json
sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
OUT = os.path.dirname(os.path.abspath(__file__))
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp("http://127.0.0.1:9333").contexts[0]
    sa = [pg for pg in c.pages if "SWYM0101" in pg.url][-1]
    resp = []
    sa.on("response", lambda r: resp.append(r) if "swym0101" in r.url.lower() else None)
    sa.get_by_text("중도", exact=True).first.click(); sa.wait_for_timeout(2500)
    print("탭 뒤 창:", [t[:200].replace(chr(10), " / ") for t in sa.locator(".WSC_LUXDialog:visible, .WSC_LUXDraggableDialog:visible").all_inner_texts()])
    print("조건:", sa.locator("span.fakeinput:visible").all_inner_texts()[:4])
    sa.get_by_role("button", name="조회", exact=True).click(); sa.wait_for_timeout(4000)
    print("조회 뒤 창:", [t[:200].replace(chr(10), " / ") for t in sa.locator(".WSC_LUXDialog:visible, .WSC_LUXDraggableDialog:visible").all_inner_texts()])
    sa.screenshot(path=os.path.join(OUT, "SWYM0101_중도.png"))
    for r in resp:
        try:
            j = r.json()
        except Exception:
            continue
        nm = r.url.split("?")[0].rstrip("/").split("/")[-1]
        q = r.url.split("?")[1][:160] if "?" in r.url else ""
        json.dump(j, open(os.path.join(OUT, f"SWYM0101_중도_{nm}.json"), "w", encoding="utf-8"), ensure_ascii=False)
        rows = j if isinstance(j, list) else next((v for v in j.values() if isinstance(v, list)), []) if isinstance(j, dict) else []
        print(nm, r.request.method, q[:120], "| 줄", len(rows), [(x.get("cd_emp"), x.get("yn_close"), x.get("yn_complete") or x.get("yn_end")) for x in rows if isinstance(x, dict)][:6])

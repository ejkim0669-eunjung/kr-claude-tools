# -*- coding: utf-8 -*-
"""고정자산등록(SAAS0101) 조사 2 (★읽기만): 조회 → 왼쪽 목록 줄 → 본보기 줄(E1 MONITOR) 골라 오른쪽 상세 칸 읽기·PNG.
목록 줄을 누르는 것(선택)만 하고 입력·저장·삭제는 안 함. Esc 금지."""
import sys, json
from playwright.sync_api import sync_playwright

SHOT = r"C:\Users\admin\AppData\Local\Temp\claude\s\208742458299\scratchpad\fa2.png"
PICK = sys.argv[1] if len(sys.argv) > 1 else "E1 MONITOR"
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp("http://127.0.0.1:9333").contexts[0]
    nw = [x for x in c.pages if "SAAS0101" in x.url][0]
    nw.bring_to_front()
    with nw.expect_response(lambda r: "saas0101" in r.url.lower() and r.request.method == "GET", timeout=30000) as rr:
        nw.locator("button:visible", has_text="조회").last.click()
    body = rr.value.json()
    rows = body.get("resultData") if isinstance(body, dict) else body
    if isinstance(rows, dict):
        rows = next((v for v in rows.values() if isinstance(v, list)), rows)
    print("응답 주소", rr.value.url.split("?")[0], "줄", len(rows) if isinstance(rows, list) else type(rows))
    if isinstance(rows, list) and rows:
        print("칸", sorted(rows[0].keys()))
        hit = [i for i, r in enumerate(rows) if PICK in str(r)]
        print("본보기", PICK, "줄 번호", hit)
        if hit:
            print(json.dumps(rows[hit[0]], ensure_ascii=False))
    nw.wait_for_timeout(2000)
    print("Grids 키", nw.evaluate("() => window.Grids ? Object.keys(Grids).slice(0, 30) : 'Grids 없음'"))
    nw.screenshot(path=SHOT)

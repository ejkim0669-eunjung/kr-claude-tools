# -*- coding: utf-8 -*-
"""조사용(읽기만): 도화기술 회계 탭 → 일반전표입력(SABK0102) 월별 11월 조회 → 응답·그리드 줄 json + 사진.
값 입력 없음: 월 드롭다운 고르기와 '조회' 버튼만."""
import sys, os, json
from playwright.sync_api import sync_playwright
HERE = os.path.dirname(os.path.abspath(__file__))
sys.stdout.reconfigure(encoding="utf-8")
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp("http://127.0.0.1:9333").contexts[0]
    tabs = [x for x in c.pages if "smarta/account/" in x.url and "도화기술" in x.locator("body").inner_text()[:3000]]
    assert len(tabs) == 1, [x.url[:60] for x in c.pages]
    sa = tabs[0]
    if "SABK0102" not in sa.url:
        cur = sa.url.split("/account/")[1][:8]
        sa.evaluate(f"() => {{ location.hash = location.hash.replace('{cur}', 'SABK0102'); }}"); sa.wait_for_timeout(7000)
    got = []
    sa.on("response", lambda r: got.append(r) if "/smarta/sabk0102" in r.url and r.request.method == "GET" else None)
    sa.screenshot(path=os.path.join(HERE, "nov_0.png"))
    # 월 칸(조회 조건) — 화면 사진 좌표 (259,184) 의 '05' 칸에 11
    sa.mouse.click(287, 184); sa.wait_for_timeout(1000)
    sa.screenshot(path=os.path.join(HERE, "nov_1.png"))
    opt = sa.locator("li:visible, div[role=option]:visible").filter(has_text="11")
    print("11 들어간 보이는 목록 항목:", opt.count(), opt.all_inner_texts()[:5])
    raise SystemExit("사진 확인용 멈춤")
    with sa.expect_response(lambda r: "/smarta/sabk0102/" in r.url and r.request.method == "GET" and "20261101" in r.url.replace("-", ""), timeout=20000) as rr:
        sa.get_by_role("button", name="조회", exact=True).locator("visible=true").last.click()
    sa.wait_for_timeout(3000)
    print("조회 주소:", rr.value.url.split("?")[1][:200])
    j = rr.value.json()
    rows = sa.evaluate("() => Grids.getActiveGrid().getDataProvider().getJsonRows(0, -1)")
    json.dump({"resp": j, "grid": rows}, open(os.path.join(HERE, "sabk0102_11월.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    print("그리드 줄", len(rows), "칸", sorted(rows[0]) if rows else None)
    sa.screenshot(path=os.path.join(HERE, "nov_2.png"))


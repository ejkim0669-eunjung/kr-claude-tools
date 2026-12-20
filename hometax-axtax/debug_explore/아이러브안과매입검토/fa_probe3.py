# -*- coding: utf-8 -*-
"""고정자산등록(SAAS0101) 조사 3 (★읽기만): 목록에서 본보기 줄 선택 → 상세 응답·오른쪽 칸 글. 입력·저장 안 함."""
import sys, json
from playwright.sync_api import sync_playwright

SHOT = r"C:\Users\admin\AppData\Local\Temp\claude\s\208742458299\scratchpad\fa3.png"
PICK = sys.argv[1] if len(sys.argv) > 1 else "E1 MONITOR"
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp("http://127.0.0.1:9333").contexts[0]
    nw = [x for x in c.pages if "SAAS0101" in x.url][0]
    nw.bring_to_front()
    nw.mouse.click(200, 280); nw.wait_for_timeout(1500)      # 목록 첫 줄(선택만)
    n = nw.evaluate("() => Grids.getActiveGrid().getDataProvider().getRowCount()")
    i = nw.evaluate(f"() => {{ const d = Grids.getActiveGrid().getDataProvider(); for (let k = 0; k < d.getRowCount(); k++) if (d.getValue(k, 'nm_fixast') === {json.dumps(PICK)}) return k; return -1 }}")
    print("목록 줄", n, "본보기", i)
    got = []
    nw.on("response", lambda r: got.append(r) if "saas0101" in r.url.lower() else None)
    nw.evaluate(f"() => {{ const g = Grids.getActiveGrid(); g.setTopItem(Math.max(0, {i} - 2)); g.setCurrent({{itemIndex: {i}, column: 'nm_fixast'}}) }}")
    nw.wait_for_timeout(3000)
    for r in got:
        try:
            print("응답", r.request.method, r.url.split("?")[0], json.dumps(r.json(), ensure_ascii=False)[:2500])
        except Exception as e:
            print("응답", r.url.split("?")[0], "본문 못 읽음", e)
    nw.screenshot(path=SHOT)

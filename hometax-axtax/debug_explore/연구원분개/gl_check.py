# -*- coding: utf-8 -*-
"""조사용(읽기만): 지금 일반전표입력 그리드 줄 읽기 — 계정 빈 줄·'11'일 줄이 있는지. 키·클릭 없음."""
import sys, os, json, collections
from playwright.sync_api import sync_playwright
HERE = os.path.dirname(os.path.abspath(__file__))
sys.stdout.reconfigure(encoding="utf-8")
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp("http://127.0.0.1:9333").contexts[0]
    sa = [x for x in c.pages if "SABK0102" in x.url][0]
    rows = sa.evaluate("() => Grids.getActiveGrid().getDataProvider().getJsonRows(0, -1)")
    json.dump(rows, open(os.path.join(HERE, "grid_now.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    print("줄", len(rows), "칸", sorted(rows[0]) if rows else None)
    st = sa.evaluate("() => { const g = Grids.getActiveGrid(); const d = g.getDataProvider(); return {cur: g.getCurrent(), states: d.getAllStateRows ? d.getAllStateRows() : null}; }")
    print("현재 칸·행 상태:", st)
    print("일자별 줄 수:", collections.Counter(str(r.get("da_date") or r.get("day") or r.get("dd")) for r in rows).most_common(40))

# -*- coding: utf-8 -*-
"""조사용: 지금 띄운 하루치(11-25) 그리드에서 열 이름 보기 + 1번 줄 계정 칸 편집칸만 열어 보고 cancel() — 값은 안 바꿈. Esc 금지."""
import sys, os, json
from playwright.sync_api import sync_playwright
HERE = os.path.dirname(os.path.abspath(__file__))
sys.stdout.reconfigure(encoding="utf-8")
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp("http://127.0.0.1:9333").contexts[0]
    sa = [x for x in c.pages if "SABK0102" in x.url][0]
    sent = []
    sa.on("request", lambda r: sent.append(f"{r.method} {r.url.split('?')[0][-50:]}") if r.method in ("POST", "PUT", "DELETE") and "smarta" in r.url else None)
    print("열:", sa.evaluate("() => Grids.getActiveGrid().getColumnNames ? Grids.getActiveGrid().getColumnNames() : Grids.getActiveGrid().getColumns().map(c => c.name)"))
    r1 = sa.evaluate("() => Grids.getActiveGrid().getDataProvider().getJsonRow(1)")
    print("1번 줄:", r1["cd_acctit"], r1["nm_acctit"], r1["sq_acttax2"])
    sa.evaluate("() => { const g = Grids.getActiveGrid(); g.setFocus && g.setFocus(); g.setCurrent({dataRow: 1, column: 'cd_acctit'}); }"); sa.wait_for_timeout(800)
    print("현재:", sa.evaluate("() => Grids.getActiveGrid().getCurrent()"))
    sa.evaluate("() => Grids.getActiveGrid().showEditor()"); sa.wait_for_timeout(800)
    print("활성 요소:", sa.evaluate("() => { const e = document.activeElement; return {tag: e.tagName, cls: e.className, v: e.tagName === 'INPUT' && e.type !== 'password' ? e.value : null}; }"))
    sa.screenshot(path=os.path.join(HERE, "edit_probe.png"))
    sa.evaluate("() => Grids.getActiveGrid().cancel()"); sa.wait_for_timeout(800)
    print("닫은 뒤 상태:", sa.evaluate("() => Grids.getActiveGrid().getDataProvider().getAllStateRows()"))
    print("1번 줄 다시:", sa.evaluate("() => Grids.getActiveGrid().getDataProvider().getJsonRow(1).cd_acctit"))
    print("보낸 쓰기 요청:", sent)

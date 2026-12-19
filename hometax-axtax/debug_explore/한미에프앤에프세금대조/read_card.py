# -*- coding: utf-8 -*-
"""읽기만: 한미에프앤에프 자동전표처리 '신용카드'(SAAC0105) 2026 매입 — 자료 칸 선택지마다 조회 → card_2026_<자료>.json. 전송·수정·삭제 안 함.
화면 조건은 au.cc_prepare(구분 2.매입·시작 0101·전표상태 전체·조회, apply=False) 그대로."""
import sys, os, re, json
HERE = os.path.dirname(os.path.abspath(__file__)); sys.path.insert(0, os.path.dirname(os.path.dirname(HERE))); sys.stdout.reconfigure(encoding="utf-8")
import wehago_autoslip_send_axtax as au
from playwright.sync_api import sync_playwright
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp("http://127.0.0.1:9333").contexts[0]
    tabs = [x for x in c.pages if "smarta.wehago.com/#/smarta/account" in x.url and "한미에프" in x.locator("body").inner_text()[:3000]]
    mine = [x for x in tabs if re.search(r"SABK0115|SAAC0105", x.url)]   # 사람이 연 다른 탭(원장·일반전표)은 건드리지 않음
    assert len(mine) == 1, f"한미 현금출납장/신용카드 탭 {len(mine)}개 (한미 탭 전체 {len(tabs)}개)"
    tabs = mine
    sc = tabs[0]; sc.bring_to_front()
    if "SAAC0105" not in sc.url:
        sc.evaluate("()=>{location.hash=location.hash.replace(/[A-Z]{4}\\d{4}/,'SAAC0105')}"); sc.wait_for_timeout(8000)
    if "SAAC0105" not in sc.url: raise SystemExit("SAAC0105 로 못 옮김 " + sc.url[:90])
    slot = lambda t: sc.locator("div.bx_slice", has=sc.locator("strong.inquiry_tit", has_text=re.compile(f"^{t}$"))).first
    got = []
    sc.on("response", lambda r: got.append(r) if re.search(r"saac0105/\d", r.url) and r.request.method == "GET" else None)
    au.cc_prepare(sc, "매입", "0101")
    src = slot("자료").locator(".fake_inputbox").first.inner_text().strip()
    print("자료 칸:", src, "/ 기간:", " ".join(sc.locator(".fake_inputbox:visible").all_inner_texts()[:6]))
    rows = sc.evaluate("()=>{const g=Grids.getActiveGrid();return g?g.getDataProvider().getJsonRows(0,-1):null}")
    if not rows and got:
        j = got[-1].json(); rows = j if isinstance(j, list) else (j.get("data") or j)
    tag = re.sub(r"\W", "", src)[:10] or "자료"
    json.dump(rows, open(os.path.join(HERE, f"card_2026_{tag}.json"), "w", encoding="utf-8"), ensure_ascii=False, default=str)
    print("줄", len(rows or []), "응답", [re.sub(r"[?].*", "", r.url)[-30:] for r in got][-3:])
    if rows: print("열", list(rows[0].keys())[:40])
    sc.screenshot(path=os.path.join(HERE, "card_screen.png"))

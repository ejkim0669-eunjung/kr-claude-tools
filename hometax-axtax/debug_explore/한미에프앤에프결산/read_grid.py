# -*- coding: utf-8 -*-
"""읽기만: 떠 있는 '저장된데이터를 사용하시겠습니까?' 에 argv[1](취소|확인) → 그리드 → grid_<이름>.json. 없으면 9월까지 다시 조회부터."""
import sys, os, re, json
HERE = os.path.dirname(os.path.abspath(__file__)); sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
FIRM = "한미에프앤에프"; ans = sys.argv[1]; N = sys.argv[3] if len(sys.argv) > 3 else "09"   # 끝 달(두 자리)
with sync_playwright() as p:
    real = p.chromium.connect_over_cdp("http://127.0.0.1:9333").contexts[0]
    hdr = lambda x: " ".join(x.evaluate("()=>[...document.querySelectorAll('button')].filter(b=>b.offsetParent&&/~/.test(b.innerText.trim())).map(b=>b.innerText.trim())"))
    sa = [x for x in real.pages if "/account" in x.url and FIRM in x.locator("body").inner_text()[:3000] and "2026.01.01" in hdr(x)][-1]
    if "SACL0101" not in sa.url:
        for b in sa.locator("button[class*=commonDialog][class*=__close]:visible").all(): b.click()
        sa.locator("a#menu_5").first.click(); sa.wait_for_timeout(1500)
        sa.locator("a#SACL0101.text_link").first.click(); sa.wait_for_timeout(6000)
    if "SACL0101" not in sa.url: raise SystemExit("결산자료입력으로 못 옮김")
    for _ in range(6):   # 늦게 뜨는 매출원가 창 X(저장 안 함)
        if sa.evaluate("()=>[...document.querySelectorAll('.dialog_data')].filter(e=>e.offsetWidth).length"):
            b = sa.locator(".dialog_data button.WSC_LUXButton:visible").first.bounding_box(); sa.mouse.click(b["x"]+b["width"]/2, b["y"]+b["height"]/2)
        sa.wait_for_timeout(1000)
    mon = [i for i in sa.locator("input:visible").all() if re.fullmatch(r"\d\d", i.input_value() or "")]
    if len(mon) == 2 and mon[1].input_value() != N:
        mon[1].click(); sa.keyboard.press("Control+A"); sa.keyboard.type(N); sa.keyboard.press("Tab"); sa.wait_for_timeout(800)
    conf = lambda: sa.locator(".WSC_LUXConfirm:visible", has_text="저장된데이터를 사용하시겠습니까")
    dlg = lambda: sa.evaluate("()=>[...document.querySelectorAll('.dialog_data')].filter(e=>e.offsetWidth).length")
    if not conf().count():
        mon = [i for i in sa.locator("input:visible").all() if re.fullmatch(r"\d\d", i.input_value() or "")]
        if [m.input_value() for m in mon] != ["01", N]: raise SystemExit(f"기간 칸 {[m.input_value() for m in mon]}")
        cfg = []
        sa.on("response", lambda r: cfg.append(r) if "common/wongacfg" in r.url and r.request.method == "GET" else None)
        sa.locator("button:visible", has_text="조회").first.click(); sa.wait_for_timeout(4000)
        if dlg():
            if not cfg or any(r.json() != [] for r in cfg): raise SystemExit("매출원가 창에 설정 있음")
            b = sa.locator(".dialog_data button.SAOverConfirm:visible", has_text="확인").first.bounding_box()
            sa.mouse.click(b["x"]+b["width"]/2, b["y"]+b["height"]/2); sa.wait_for_timeout(4000)
    if conf().count() != 1: raise SystemExit("저장된데이터 창 없음")
    hits = []
    sa.on("response", lambda r: hits.append(r) if "/smarta/sacl0101/?" in r.url else None)
    b = conf().locator("button", has_text=ans).first.bounding_box()
    sa.mouse.click(b["x"]+b["width"]/2, b["y"]+b["height"]/2); sa.wait_for_timeout(8000)
    print("응답", [re.sub(r"&timestamp.*", "", r.url)[-60:] for r in hits])
    rows = sa.evaluate("()=>Grids.getActiveGrid().getDataProvider().getJsonRows(0,-1)")
    if len(rows) < 10 or not any("매출액" in r["nm_item"] for r in rows): raise SystemExit(f"그리드 {len(rows)}줄 이상함")
    if not any(f"dm_saend=2026{N}" in r.url for r in hits): raise SystemExit(f"{N}월까지 응답 아님")
    json.dump([{k: r.get(k) for k in ("nm_item", "p0", "p1", "p2")} for r in rows], open(os.path.join(HERE, f"grid_{ans}{sys.argv[2] if len(sys.argv) > 2 else ''}.json"), "w", encoding="utf-8"), ensure_ascii=False)
    print(ans, len(rows), "줄 저장")

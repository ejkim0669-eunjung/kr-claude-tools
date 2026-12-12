# -*- coding: utf-8 -*-
"""읽기만: 코드변환 창 칸 이름만 읽고 취소."""
import sys
sys.path.insert(0, r"C:\hometax-axtax")
import wehago_research_salary_axtax as W, wehago_code_convert_axtax as C
from playwright.sync_api import sync_playwright
sys.stdout.reconfigure(encoding="utf-8")
W.FIRM = "에이블투앤티포"
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(W.CDP).contexts[0]
    sa = W.open_slip(c); sa.bring_to_front()
    W.show_period(sa, "1006", "1006")
    puts = []
    sa.on("request", lambda r: puts.append(r.url) if r.method in ("PUT", "POST", "DELETE") and "sabk0102" in r.url else None)
    sa.evaluate("() => { const g = Grids.getActiveGrid(); g.checkAll(false); g.checkRow(0, true); }"); sa.wait_for_timeout(800)
    sa.locator("button#Trans").filter(visible=True).first.evaluate("e => e.click()"); sa.wait_for_timeout(2000)
    t = sa.evaluate("""() => { const b=[...document.querySelectorAll('button.SAOverConfirm')].find(e=>e.offsetParent);
        let e=b; for(let k=0;k<8&&e;k++){ e=e.parentElement; if(e && /코드변환|변경/.test(e.innerText) && e.innerText.length>40) break; } return e?e.innerText:''; }""")
    print(t[:1500])
    print("placeholder", [x.inner_text() for x in sa.locator("span.fakeinput").filter(visible=True).all()])
    print("input", sa.evaluate("() => [...document.querySelectorAll('input')].filter(e=>e.offsetParent).map(e=>(e.placeholder||'')+'|'+(e.id||'')+'|'+e.type).slice(0,40)"))
    C.foot(sa, "취소"); sa.wait_for_timeout(800)
    sa.evaluate("() => Grids.getActiveGrid().checkAll(false)")
    print("쓰기 요청", puts)

# -*- coding: utf-8 -*-
"""아이러브안과의원(본 회사, '(급여)' 아님) SmartA 를 열어 두기. 줄 글로 회사를 확인하고, 연 뒤 SmartA 머리 상호도 확인."""
import re, sys
sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
ROWTXT = "e=>{let n=e;for(let k=0;k<8&&n;k++){n=n.parentElement;if(n&&n.innerText&&n.innerText.length>30)break}return n?n.innerText:''}"
def open_ilove(ctx, close_old=True):
    if close_old:
        for pg in ctx.pages:
            if "smarta.wehago.com" in pg.url: pg.close()
    m = [pg for pg in ctx.pages if "wehago.com/#/main" in pg.url][0]
    box = m.get_by_placeholder(re.compile(r"^회사명, 사업자등록번호"))
    box.fill(""); m.wait_for_timeout(500); box.fill("아이러브안과의원"); box.press("Enter"); m.wait_for_timeout(4000)
    b = m.locator("button.btn_quick:visible", has_text="회계")
    hit = [i for i in range(b.count()) if re.match(r"\s*아이러브안과의원\s+139-99-61707", b.nth(i).evaluate(ROWTXT))]
    if len(hit) != 1: sys.exit(f"맞는 줄 {len(hit)}개 — 멈춤")
    with ctx.expect_page(timeout=20000) as np: b.nth(hit[0]).click()
    sa = np.value; sa.wait_for_load_state("domcontentloaded"); sa.wait_for_timeout(7000)
    head = sa.evaluate("()=>document.body.innerText.slice(0,2000)")
    if "아이러브안과의원" not in head or "(급여)" in head.split("기\n")[0]:
        sys.exit("SmartA 상호 확인 실패 — 멈춤")
    return sa
if __name__ == "__main__":
    with sync_playwright() as p:
        ctx = p.chromium.connect_over_cdp("http://127.0.0.1:9333").contexts[0]
        sa = open_ilove(ctx); sa.bring_to_front()
        t = sa.evaluate("()=>document.body.innerText"); i = t.find("아이러브안과의원")
        print("열림:", repr(t[max(0, i-20):i+40]))

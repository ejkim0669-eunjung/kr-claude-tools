# -*- coding: utf-8 -*-
"""위하고 메인 검색 '아이러브' → '회계' 버튼 줄 글(상호·번호 앞부분) 보기. 읽기만."""
import re, sys
sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
with sync_playwright() as p:
    ctx = p.chromium.connect_over_cdp("http://127.0.0.1:9333").contexts[0]
    m = [pg for pg in ctx.pages if "wehago.com/#/main" in pg.url][0]
    box = m.get_by_placeholder(re.compile(r"^회사명, 사업자등록번호"))
    box.fill(sys.argv[1]); box.press("Enter"); m.wait_for_timeout(3000)
    b = m.locator("button.btn_quick:visible", has_text="회계")
    for i in range(b.count()):
        t = b.nth(i).evaluate("e=>{let n=e;for(let k=0;k<8&&n;k++){n=n.parentElement;if(n&&n.innerText&&n.innerText.length>30)break}return n?n.innerText:''}")
        print(i, re.sub(r"\s+", " ", t)[30:200])

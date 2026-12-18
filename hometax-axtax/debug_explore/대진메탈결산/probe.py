# -*- coding: utf-8 -*-
"""조사(읽기만): 대진메탈 SmartA 머리 기수, SACL0101 조회 응답 주소"""
import sys, os, re
HERE = os.path.dirname(os.path.abspath(__file__)); sys.path.insert(0, os.path.dirname(os.path.dirname(HERE))); sys.stdout.reconfigure(encoding="utf-8")
import wehago_research_salary_axtax as w, wehago_invest_check_axtax as inv
from playwright.sync_api import sync_playwright
w.FIRM = "대진메탈"
with sync_playwright() as p:
    real = p.chromium.connect_over_cdp(w.CDP).contexts[0]
    m0 = [x for x in real.pages if x.url.startswith("https://www.wehago.com/#/main")][0]
    class C:
        pages = property(lambda self: [x for x in real.pages if not x.url.startswith("https://www.wehago.com/#/main") or x == m0])
        def __getattr__(self, k): return getattr(real, k)
    tabs = [x for x in real.pages if "smarta.wehago.com/#/smarta/account" in x.url and "대진메탈" in x.locator("body").inner_text()[:3000]]
    print("대진메탈 탭", len(tabs), [x.url[:70] for x in tabs])
    sa = tabs[0]; sa.bring_to_front()
    print("머리:", inv.hdr(sa))
    urls = []
    sa.on("response", lambda r: urls.append((r.request.method, r.url[:160])) if re.search("sacl0101|wongacfg", r.url) else None)
    sa.evaluate("()=>location.hash=location.hash.replace(/account(\\/[A-Z]{4}\\d{4})?/, 'account/SACL0101')"); sa.wait_for_timeout(9000)
    for b in sa.locator(".dialog_data button.WSC_LUXButton:visible").all():
        bb = b.bounding_box(); sa.mouse.click(bb["x"]+bb["width"]/2, bb["y"]+bb["height"]/2)
    sa.wait_for_timeout(1500)
    print("기간칸:", [i.input_value() for i in sa.locator("input:visible").all() if re.fullmatch(r"\d\d|\d{4}.*", i.input_value() or "")][:6])
    sa.locator("button:visible", has_text="조회").first.click(); sa.wait_for_timeout(5000)
    print("창 떠 있음:", sa.evaluate("()=>[...document.querySelectorAll('.dialog_data')].filter(e=>e.offsetWidth).map(e=>e.innerText.slice(0,200))"))
    for u in urls: print(u)
    sa.screenshot(path=os.path.join(HERE, "probe.png"))

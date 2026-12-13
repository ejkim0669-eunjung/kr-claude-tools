"""열린 SmartA 탭 앞으로 + 보이는 글씨 앞부분 (숫자 가림) + 찍기."""
import os, sys, re; sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from playwright.sync_api import sync_playwright
from axtax_common import CDP
with sync_playwright() as p:
    ctx = p.chromium.connect_over_cdp(CDP).contexts[0]
    sa = [x for x in ctx.pages if "smarta.wehago.com" in x.url][-1]
    sa.bring_to_front(); sa.wait_for_timeout(1500)
    t = sa.evaluate("()=>document.body.innerText")
    print(re.sub(r"\d", "9", " | ".join(t.split("\n")))[:1500])
    if len(sys.argv) > 1: sa.screenshot(path=sys.argv[1], timeout=15000)

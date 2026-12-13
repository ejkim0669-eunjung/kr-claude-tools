"""열린 SmartA 의 location.hash 메뉴 ID 바꾸고 제목·찍기 (읽기만). 인자: 메뉴ID 그림파일"""
import os, sys, re; sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from playwright.sync_api import sync_playwright
from axtax_common import CDP
mid, shot = sys.argv[1], sys.argv[2]
with sync_playwright() as p:
    ctx = p.chromium.connect_over_cdp(CDP).contexts[0]
    sa = [x for x in ctx.pages if "smarta.wehago.com" in x.url][-1]
    sa.evaluate("m=>{location.hash=location.hash.replace(/SAAC\\d{4}/,m)}", mid); sa.wait_for_timeout(6000)
    print(sa.url.split("?")[0])
    sa.screenshot(path=shot)
